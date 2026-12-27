"""Apply a validated profile to Word page setup and paragraph styles."""

from docx.enum.section import WD_ORIENT
from docx.enum.style import WD_STYLE_TYPE
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING, WD_TAB_ALIGNMENT, WD_TAB_LEADER
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor

from agentdocxkit.domain.layout import Caption, Profile, Typography
from agentdocxkit.domain.numbered import NUMBERED_BLOCKS
from agentdocxkit.ooxml import style_names
from agentdocxkit.ooxml.xml import first_line, fonts, node, spacing_lines

ALIGNMENTS = {
    "left": WD_ALIGN_PARAGRAPH.LEFT,
    "center": WD_ALIGN_PARAGRAPH.CENTER,
    "right": WD_ALIGN_PARAGRAPH.RIGHT,
    "justify": WD_ALIGN_PARAGRAPH.JUSTIFY,
}


def rgb(value):
    return RGBColor.from_string(value.upper())


def _line_height(config, size_pt):
    if config.line_spacing_rule == "multiple":
        return config.line_spacing * size_pt
    if config.line_spacing_rule == "at_least":
        return max(config.line_spacing, size_pt)
    return config.line_spacing


def configure_document(document, profile: Profile, *, cover: bool = False) -> None:
    configure_languages(document, profile.typography)
    _set_compatibility(document)
    styles = _Styles(document, profile)
    styles.page_setup()
    styles.apply()
    if cover:
        styles.cover()
    if profile.contents.enabled:
        styles.contents()


def _set_compatibility(document) -> None:
    # Word 2013+ layout rules. Leave unrelated compatibility flags unchanged.
    (mode,) = document.settings.element.xpath("./w:compat/w:compatSetting[@w:name='compatibilityMode']")
    mode.set(qn("w:val"), "15")


def configure_languages(document, typography: Typography) -> None:
    # The bundled template also carries a stale Word 2010 styles snapshot.
    for rid, rel in list(document.part.rels.items()):
        if rel.reltype == "http://schemas.microsoft.com/office/2007/relationships/stylesWithEffects":
            document.part.drop_rel(rid)

    (defaults,) = document.styles.element.xpath("./w:docDefaults/w:rPrDefault/w:rPr/w:lang")
    (theme,) = document.settings.element.xpath("./w:themeFontLang")
    for element in (defaults, theme):
        element.set(qn("w:val"), typography.language)
        element.set(qn("w:eastAsia"), typography.east_asia_language)
        element.attrib.pop(qn("w:bidi"), None)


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

    def _style(
        self,
        name,
        size,
        *,
        align="left",
        line=1.0,
        line_rule="multiple",
        bold=False,
        italic=False,
        role=None,
        font=None,
        before=0,
        after=0,
    ):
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
        style.font.cs_bold = bold
        style.font.cs_italic = italic
        if name in ("Title", "Subtitle"):
            for prop in style.element.xpath("./w:rPr/w:spacing|./w:rPr/w:kern|./w:pPr/w:numPr"):
                prop.getparent().remove(prop)
        role = role or self.profile.body
        fonts(rpr, font or role.font, role.east_asia_font)
        size_cs = rpr.find(qn("w:szCs"))
        if size_cs is None:
            size_cs = node("szCs")
            rpr.insert_element_before(
                size_cs, "w:highlight", "w:u", "w:effect", "w:bdr", "w:shd", "w:fitText", "w:vertAlign", "w:rtl", "w:cs"
            )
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

    def cover(self):
        cover = self.profile.cover
        self._style(style_names.COVER_LOGO, cover.field_size_pt, align="center", after=28)
        self._style(
            style_names.COVER_TITLE,
            cover.title_size_pt,
            role=cover,
            align="center",
            bold=True,
            before=cover.title_before_pt,
            after=18,
        )
        self._style(
            style_names.COVER_SUBTITLE, cover.field_size_pt, role=cover, align="center", after=cover.subtitle_after_pt
        )
        self._style(style_names.COVER_FIELD, cover.field_size_pt, role=cover, align="center", after=10)

    def contents(self):
        contents = self.profile.contents
        self._style(
            style_names.CONTENTS_TITLE,
            self.profile.title.size_pt,
            role=self.profile.title,
            align="center",
            bold=True,
            after=14,
        ).paragraph_format.keep_with_next = True
        if contents.line_spacing:
            for level in range(1, 7):
                name = f"TOC {level}"
                if name not in self.doc.styles:
                    self.doc.styles.add_style(name, WD_STYLE_TYPE.PARAGRAPH, builtin=True)
                style = self.doc.styles[name]
                style.base_style = self.doc.styles["Normal"]
                fmt = style.paragraph_format
                first_line(style.element, 0, self.profile.body.size_pt)
                fmt.left_indent = Pt((level - 1) * self.profile.body.size_pt)
                fmt.tab_stops.add_tab_stop(Cm(self.profile.page.body_width), WD_TAB_ALIGNMENT.RIGHT, WD_TAB_LEADER.DOTS)
                fmt.line_spacing = contents.line_spacing
                fmt.space_before = fmt.space_after = Pt(0)

    def apply(self):
        p = self.profile
        body = p.body
        body_spacing = {"line": body.line_spacing, "line_rule": body.line_spacing_rule}
        normal = self._style(
            "Normal", body.size_pt, align=body.alignment, **body_spacing, before=body.before_pt, after=body.after_pt
        )
        first_line(normal.element, body.first_line_chars, body.size_pt)
        if body.keep_together:
            normal.paragraph_format.keep_together = True
        spacing_lines(normal, before=0 if body.before_pt == 0 else None, after=0 if body.after_pt == 0 else None)

        for name, config in (("Title", p.title), ("Subtitle", p.subtitle)):
            style = self._style(
                name,
                config.size_pt,
                role=config,
                bold=config.bold,
                align=config.alignment,
                line=config.line_spacing,
                line_rule=config.line_spacing_rule,
                before=config.before_pt,
                after=config.after_pt,
            )
            style.paragraph_format.keep_with_next = True
            ppr = style.element.get_or_add_pPr()
            for tag in ("pBdr", "contextualSpacing"):
                element = ppr.find(qn(f"w:{tag}"))
                if element is not None:
                    ppr.remove(element)

        for index, level in enumerate(p.headings.levels, 1):
            heading = self._style(
                f"Heading {index}",
                level.size_pt,
                **body_spacing,
                role=p.headings,
                align=level.alignment or p.headings.alignment,
                bold=p.headings.bold,
            )
            heading.paragraph_format.keep_with_next = p.headings.keep_with_next
            if level.page_break_before:
                heading.paragraph_format.page_break_before = True
            spacing_lines(
                heading,
                before=p.headings.before_lines,
                after=p.headings.after_lines,
                line_height=_line_height(body, level.size_pt),
            )

        for kind in NUMBERED_BLOCKS.values():
            if kind.caption_style is None:
                continue
            caption = kind.settings(p)
            assert isinstance(caption, Caption)
            style = self._style(
                kind.caption_style, caption.size_pt, role=caption, align=caption.alignment, bold=caption.bold
            )
            spacing_lines(
                style, before=caption.before_lines, after=caption.after_lines, line_height=caption.size_pt * 1.15
            )
        self._style(style_names.FIGURE, p.figure_caption.size_pt, align=p.figures.alignment)
        self._style(style_names.TABLE_TEXT, p.tables.size_pt, role=p.tables, align=p.tables.cell_alignment)
        equation_rule = "at_least" if body.line_spacing_rule == "exact" else body.line_spacing_rule
        self._style(style_names.EQUATION, body.size_pt, line=body.line_spacing, line_rule=equation_rule)
        self._style(style_names.QUOTE, body.size_pt, **body_spacing, italic=p.quotes.italic)
        self._style(style_names.LIST, body.size_pt, **body_spacing)
        self.doc.styles.add_style(style_names.CODE_TABLE_STYLE, WD_STYLE_TYPE.TABLE)
        self._style(style_names.CODE, p.typography.code_pt, font=p.typography.code_font, line=1.1)
        self._style(
            style_names.REFERENCES,
            p.references.size_pt,
            **body_spacing,
            role=p.references,
            align=p.references.alignment,
        )
        references = self._style(
            style_names.REFERENCES_HEADING,
            p.references.heading_size_pt,
            align=p.references.heading_alignment,
            **body_spacing,
            role=p.references,
            bold=True,
        )
        references.paragraph_format.keep_with_next = True
        gap = p.references.heading_spacing_lines
        spacing_lines(references, before=gap, after=gap, line_height=_line_height(body, p.references.heading_size_pt))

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
