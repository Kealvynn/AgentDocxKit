"""Render an editable cover and a native Word table of contents."""

from copy import deepcopy

from docx.enum.section import WD_SECTION
from docx.enum.style import WD_STYLE_TYPE
from docx.oxml.ns import qn
from docx.shared import Pt

from agentdocxkit.domain.conventions import TOC_PLACEHOLDER
from agentdocxkit.domain.project import MinimalCover
from agentdocxkit.ooxml import style_names
from agentdocxkit.ooxml.xml import field, toc_instruction
from agentdocxkit.preparation import ReadyDocument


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


def front_matter(document, ready: ReadyDocument, render_front):
    source, profile = ready.manuscript, ready.profile
    cover = ready.cover if isinstance(ready.cover, MinimalCover) else None
    if ready.cover is None:
        first = source.chapters[0]
        if first.title:
            document.add_paragraph(first.title, "Title")
        if first.subtitle:
            document.add_paragraph(first.subtitle, "Subtitle")
    # External covers are prepended as a separate section after rendering.
    elif cover is not None:
        if cover_logo := ready.resources.cover_logo:
            paragraph = document.add_paragraph(style=style_names.COVER_LOGO)
            cover_logo.insert(paragraph.add_run(), cover.logo_alt)
        document.add_paragraph(cover.title, style_names.COVER_TITLE)
        if cover.subtitle:
            document.add_paragraph(cover.subtitle, style_names.COVER_SUBTITLE)
        for label, value in cover.fields:
            paragraph = document.add_paragraph(label + "  ", style_names.COVER_FIELD)
            paragraph.add_run(value or "_" * 16).underline = bool(value)
    has_front = any(chapter.blocks for chapter in source.front_chapters)
    if has_front:
        if cover:
            _new_page_section(document)
        render_front(source.front_chapters)
    contents = profile.contents
    if contents.enabled:
        title = document.add_paragraph(contents.title, style_names.CONTENTS_TITLE)
        if cover or has_front:
            title.paragraph_format.page_break_before = True
        paragraph = document.add_paragraph()
        field(paragraph, toc_instruction(profile, document.styles), TOC_PLACEHOLDER)

    return _new_page_section(document) if cover or has_front or contents.enabled else document.sections[0]


def _new_page_section(document):
    section = document.add_section(WD_SECTION.NEW_PAGE)
    boundary = document.paragraphs[-1].paragraph_format
    boundary.keep_with_next = False
    boundary.space_before = boundary.space_after = Pt(0)
    boundary.line_spacing = Pt(1)
    return section
