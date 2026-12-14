"""Render an editable cover and a native Word table of contents."""

from copy import deepcopy
from io import BytesIO

from docx.enum.section import WD_SECTION
from docx.enum.style import WD_STYLE_TYPE
from docx.oxml.ns import qn
from docx.shared import Cm, Pt

from . import style_names
from .style_names import FRONT_ENTRY, REFERENCES_HEADING
from .word_xml import TOC_PLACEHOLDER, field


def heading_variant(document, level: int, name: str):
    if name not in document.styles:
        original = document.styles[f"Heading {level}"]
        style = document.styles.add_style(name, WD_STYLE_TYPE.PARAGRAPH)
        style.base_style = document.styles["Normal"]
        for part in (original.element.pPr, original.element.rPr):
            copied = deepcopy(part)
            for child in list(copied):
                if child.tag in {qn("w:outlineLvl"), qn("w:numPr")}:
                    copied.remove(child)
            style.element.append(copied)
    return name


def front_matter(document, profile, cover, cover_logo, front_chapters, render_front):
    has_front = any(chapter.blocks for chapter in front_chapters)
    if cover is None and not profile.contents.enabled and not has_front:
        return document.sections[0]
    if cover is not None:
        layout = profile.cover
        if cover_logo is not None:
            paragraph = document.add_paragraph(style=style_names.COVER_LOGO)
            width = Cm(min(layout.logo_width_cm, profile.page.body_width))
            shape = paragraph.add_run().add_picture(BytesIO(cover_logo), width=width)
            if cover.logo_alt:
                shape._inline.docPr.set("descr", cover.logo_alt)
        document.add_paragraph(cover.title, style_names.COVER_TITLE)
        if cover.subtitle:
            document.add_paragraph(cover.subtitle, style_names.COVER_SUBTITLE)
        for label, value in cover.fields:
            paragraph = document.add_paragraph(label + "  ", style_names.COVER_FIELD)
            paragraph.add_run(value or "_" * 16).underline = bool(value)
    if has_front:
        if cover is not None:
            _new_page_section(document)
        render_front(front_chapters)
    contents = profile.contents
    if contents.enabled:
        title = document.add_paragraph(contents.title, style_names.CONTENTS_TITLE)
        if cover is not None or has_front:
            title.paragraph_format.page_break_before = True
        paragraph = document.add_paragraph()
        levels = range(contents.first_level, contents.last_level + 1)
        extra_styles = [
            f"{FRONT_ENTRY} {level},{level}" for level in levels if f"{FRONT_ENTRY} {level}" in document.styles
        ]
        if profile.references.toc_level and profile.references.heading.strip():
            extra_styles.append(f"{REFERENCES_HEADING},{profile.references.toc_level}")
        switches = rf' \t "{",".join(extra_styles)}"' if extra_styles else ""
        field(
            paragraph,
            rf'TOC \o "{contents.first_level}-{contents.last_level}" \h \z' + switches,
            TOC_PLACEHOLDER,
        )

    return _new_page_section(document)


def _new_page_section(document):
    section = document.add_section(WD_SECTION.NEW_PAGE)
    boundary = document.paragraphs[-1].paragraph_format
    boundary.keep_with_next = False
    boundary.space_before = boundary.space_after = Pt(0)
    boundary.line_spacing = Pt(1)
    return section
