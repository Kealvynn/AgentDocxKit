"""Apply a validated profile to Word page setup and paragraph styles."""

from docx.enum.section import WD_ORIENT
from docx.enum.style import WD_STYLE_TYPE
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor

from .numbered import NUMBERED_BLOCKS
from .profiles import Profile
from .word_xml import first_line, fonts, node, spacing_lines


ALIGNMENTS = {
    "left": WD_ALIGN_PARAGRAPH.LEFT,
    "center": WD_ALIGN_PARAGRAPH.CENTER,
    "right": WD_ALIGN_PARAGRAPH.RIGHT,
    "justify": WD_ALIGN_PARAGRAPH.JUSTIFY,
}
CODE_TABLE_STYLE = "ADK Code Table"

def rgb(value):
    return RGBColor.from_string(value.upper())


def _line_height(config, size_pt):
    if config.line_spacing_rule == "multiple":
        return config.line_spacing * size_pt
    if config.line_spacing_rule == "at_least":
        return max(config.line_spacing, size_pt)
    return config.line_spacing


def configure_document(document, profile: Profile) -> None:
    styles = _Styles(document, profile)
    styles.page_setup()
    styles.apply()


class _Styles:
    def __init__(self, document, profile: Profile):
        self.doc = document
        self.profile = profile

    def page_setup(self):
        layout = self.profile.page
        section = self.doc.sections[0]
        if layout.width_cm > layout.height_cm:
            section.orientation = WD_ORIENT.LANDSCAPE
        section.page_width = Cm(layout.width_cm)
        section.page_height = Cm(layout.height_cm)
        section.top_margin = Cm(layout.top_cm)
        section.bottom_margin = Cm(layout.bottom_cm)
        section.left_margin = Cm(layout.left_cm)
        section.right_margin = Cm(layout.right_cm)
        section.footer_distance = Cm(self.profile.footer.distance_cm)

    def _style(self, name, size, *, align="left", line=1.0, line_rule="multiple", bold=False, italic=False,
               role=None, font=None, before=0, after=0):
        if name in self.doc.styles:
            style = self.doc.styles[name]
        else:
            style = self.doc.styles.add_style(name, WD_STYLE_TYPE.PARAGRAPH)
        if name != "Normal":
            style.base_style = self.doc.styles["Normal"]
        size = round(size * 2) / 2
        style.font.size = Pt(size)
        style.font.bold = bold
        style.font.italic = italic
        style.font.color.rgb = rgb(self.profile.typography.color)
        rpr = style.element.get_or_add_rPr()
        role = role or self.profile.body
        fonts(rpr, font or role.font, role.east_asia_font)
        size_cs = rpr.find(qn("w:szCs"))
        if size_cs is None:
            size_cs = node("szCs")
            rpr.insert_element_before(size_cs, "w:highlight", "w:u", "w:effect", "w:bdr",
                                      "w:shd", "w:fitText", "w:vertAlign", "w:rtl", "w:cs")
        size_cs.set(qn("w:val"), str(round(size * 2)))
        pf = style.paragraph_format
        pf.alignment = ALIGNMENTS[align]
        pf.line_spacing = line if line_rule == "multiple" else Pt(line)
        if line_rule == "at_least":
            pf.line_spacing_rule = WD_LINE_SPACING.AT_LEAST
        pf.space_before = Pt(before)
        pf.space_after = Pt(after)
        first_line(style.element, 0, size)
        return style

    def apply(self):
        p = self.profile
        body = p.body
        body_spacing = {"line": body.line_spacing, "line_rule": body.line_spacing_rule}
        normal = self._style("Normal", body.size_pt, align=body.alignment, **body_spacing,
                             before=body.before_pt, after=body.after_pt)
        first_line(normal.element, body.first_line_chars, body.size_pt)
        spacing_lines(normal, before=0 if body.before_pt == 0 else None,
                      after=0 if body.after_pt == 0 else None)

        for name, config in (("Title", p.title), ("Subtitle", p.subtitle)):
            style = self._style(name, config.size_pt, role=config, bold=config.bold, align=config.alignment,
                                line=config.line_spacing, line_rule=config.line_spacing_rule,
                                before=config.before_pt, after=config.after_pt)
            style.paragraph_format.keep_with_next = True
            ppr = style.element.get_or_add_pPr()
            for tag in ("pBdr", "contextualSpacing"):
                element = ppr.find(qn(f"w:{tag}"))
                if element is not None:
                    ppr.remove(element)

        for index, level in enumerate(p.headings.levels, 1):
            heading = self._style(f"Heading {index}", level.size_pt, **body_spacing,
                                  role=p.headings, align=p.headings.alignment, bold=p.headings.bold)
            heading.paragraph_format.keep_with_next = p.headings.keep_with_next
            spacing_lines(heading, before=p.headings.before_lines, after=p.headings.after_lines,
                          line_height=_line_height(body, level.size_pt))

        for kind in NUMBERED_BLOCKS.values():
            if kind.caption_style is None:
                continue
            caption = getattr(p, kind.profile_section)
            style = self._style(kind.caption_style, caption.size_pt, role=caption,
                                align=caption.alignment, bold=caption.bold)
            spacing_lines(style, before=caption.before_lines, after=caption.after_lines,
                          line_height=caption.size_pt * 1.15)
        self._style("ADK Figure", p.figure_caption.size_pt, align=p.figures.alignment)
        self._style("ADK Table Text", p.tables.size_pt, role=p.tables, align=p.tables.cell_alignment)
        equation_rule = "at_least" if body.line_spacing_rule == "exact" else body.line_spacing_rule
        self._style("ADK Equation", body.size_pt, line=body.line_spacing, line_rule=equation_rule)
        self._style("ADK Quote", body.size_pt, **body_spacing, italic=p.quotes.italic)
        self._style("ADK List", body.size_pt, **body_spacing)
        self.doc.styles.add_style(CODE_TABLE_STYLE, WD_STYLE_TYPE.TABLE)
        self._style("ADK Code", p.typography.code_pt, font=p.typography.code_font, line=1.1)
        self._style("ADK References", p.references.size_pt, **body_spacing, role=p.references,
                    align=p.references.alignment)
        references = self._style("ADK References Heading", p.references.heading_size_pt,
                                 align=p.references.heading_alignment, **body_spacing, role=p.references, bold=True)
        references.paragraph_format.keep_with_next = True
        gap = p.references.heading_spacing_lines
        spacing_lines(references, before=gap, after=gap,
                      line_height=_line_height(body, p.references.heading_size_pt))

        if p.footer.page_numbers:
            self._style("Footer", p.footer.size_pt, role=p.footer, align=p.footer.alignment)

        math_properties = self.doc.settings.element.find(qn("m:mathPr"))
        if math_properties is None:
            math_properties = OxmlElement("m:mathPr")
            self.doc.settings.element.append(math_properties)
        math_font = math_properties.find(qn("m:mathFont"))
        if math_font is None:
            math_font = OxmlElement("m:mathFont")
            math_properties.insert(0, math_font)
        math_font.set(qn("m:val"), p.typography.math_font)
