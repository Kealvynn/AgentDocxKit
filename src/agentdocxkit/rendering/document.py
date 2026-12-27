"""Render a validated manuscript as a native Word document."""

from contextlib import contextmanager
from copy import deepcopy

from docx import Document
from docx.enum.table import WD_ALIGN_VERTICAL, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_BREAK, WD_TAB_ALIGNMENT
from docx.opc.constants import RELATIONSHIP_TYPE
from docx.oxml.ns import qn
from docx.shared import Cm, Pt

from agentdocxkit.domain.conventions import (
    BODY_BOOKMARK,
    PROFILE_PREFIX,
    bookmark_name,
    chapter_bookmark,
    source_bookmark,
)
from agentdocxkit.domain.model import (
    Bibliography,
    Break,
    CaptionedBlock,
    CodeBlock,
    Equation,
    Figure,
    Heading,
    ListBlock,
    Paragraph,
    Quote,
)
from agentdocxkit.domain.numbered import caption_settings
from agentdocxkit.domain.project import MinimalCover
from agentdocxkit.domain.semantics import Target
from agentdocxkit.ooxml import style_names
from agentdocxkit.ooxml.cover_import import prepend_cover
from agentdocxkit.ooxml.math import style_math
from agentdocxkit.ooxml.style_names import CODE_TABLE_STYLE, REFERENCES_HEADING, heading_style
from agentdocxkit.ooxml.styles import ALIGNMENTS, configure_document, rgb
from agentdocxkit.ooxml.xml import Level, Numbering, attach_numbering, field, fonts, node
from agentdocxkit.preparation.document import ReadyDocument
from agentdocxkit.rendering.frontmatter import front_matter, heading_variant

_TABLE_ALIGNMENTS = {
    "left": WD_TABLE_ALIGNMENT.LEFT,
    "center": WD_TABLE_ALIGNMENT.CENTER,
    "right": WD_TABLE_ALIGNMENT.RIGHT,
}
_VERTICAL_ALIGNMENTS = {
    "top": WD_ALIGN_VERTICAL.TOP,
    "center": WD_ALIGN_VERTICAL.CENTER,
    "bottom": WD_ALIGN_VERTICAL.BOTTOM,
}


def render(ready: ReadyDocument, stream) -> None:
    document = _Renderer(ready).build()
    if external := ready.resources.cover_docx:
        prepend_cover(external.document, document)
    document.save(stream)


def _set_properties(document, ready: ReadyDocument) -> None:
    # Only the title and profile identifier describe this newly generated draft.
    properties = document.core_properties
    properties._element.clear()
    if ready.title:
        properties.title = ready.title
    properties.identifier = PROFILE_PREFIX + ready.profile_fingerprint

    # Word can regenerate statistics and previews after pagination.
    rels = document.part.package.rels
    for rid, rel in list(rels.items()):
        if rel.reltype in (RELATIONSHIP_TYPE.EXTENDED_PROPERTIES, RELATIONSHIP_TYPE.THUMBNAIL):
            del rels[rid]


class _Renderer:
    def __init__(self, ready: ReadyDocument):
        self.ready = ready
        self.profile = ready.profile
        self.doc = Document()
        self.numbering = Numbering(self.doc)
        self.list_definitions: dict[tuple[bool, int], int] = {}
        self.heading_num = None
        self.bookmark_id = 0
        self._drawing_id: int | None = None
        self.in_front = False
        self.source_indices = {path: index for index, path in enumerate(ready.manuscript.sources)}
        configure_document(self.doc, self.profile, cover=isinstance(ready.cover, MinimalCover))
        self._heading_numbering()

    def build(self):
        source = self.ready.manuscript
        cover = self.ready.cover
        _set_properties(self.doc, self.ready)
        if cover is None:
            if source.title:
                self.doc.add_paragraph(source.title, "Title")
            if source.subtitle:
                self.doc.add_paragraph(source.subtitle, "Subtitle")
        self.in_front = True
        body_section = front_matter(
            self.doc,
            self.profile,
            cover if isinstance(cover, MinimalCover) else None,
            self.ready.resources.cover_logo,
            source.front_chapters,
            self._chapters,
        )
        self.in_front = False
        self._footer(body_section)
        body = self.doc.element.body
        start = len(body) - 1
        self._chapters(source.body_chapters)
        if paragraphs := self._rendered_paragraphs(start):
            self._mark_range(BODY_BOOKMARK, paragraphs[0], paragraphs[0], collapsed=True)
        return self.doc

    def _chapters(self, chapters):
        chapters = [chapter for chapter in chapters if chapter.blocks]
        for index, chapter in enumerate(chapters):
            start = len(self.doc.element.body) - 1
            following = chapters[index + 1].blocks[0] if index + 1 < len(chapters) else None
            self._blocks(chapter.blocks, following=following)
            if chapter.has_content and (paragraphs := self._rendered_paragraphs(start)):
                name = chapter_bookmark(self.ready.manuscript.path, chapter.path)
                self._mark_range(name, paragraphs[0], paragraphs[-1])

    def _rendered_paragraphs(self, start):
        return [p for block in self.doc.element.body[start:-1] for p in block.iter(qn("w:p"))]

    def _mark_range(self, name, first, last, *, collapsed=False):
        self.bookmark_id += 1
        start = node("bookmarkStart", id=self.bookmark_id, name=name)
        end = node("bookmarkEnd", id=self.bookmark_id)
        first.insert(1 if first.pPr is not None else 0, start)
        if collapsed:
            start.addnext(end)
        else:
            last.append(end)

    def _heading_numbering(self):
        settings = self.profile.headings
        if settings.numbering == "none":
            return
        styles = [self.doc.styles[f"Heading {index}"] for index in range(1, len(settings.levels) + 1)]
        levels = [
            Level(
                level.format,
                level.pattern,
                level.suffix,
                style=style.style_id,
                size_pt=level.size_pt,
                bold=settings.bold,
            )
            for level, style in zip(settings.levels, styles, strict=True)
        ]
        definition = self.numbering.define(levels, settings.font, settings.east_asia_font)
        self.heading_num = self.numbering.instance(definition)
        for style in styles:
            num_pr = style.element.get_or_add_pPr().get_or_add_numPr()
            num_pr.get_or_add_numId().val = self.heading_num

    def _footer(self, section):
        config = self.profile.footer
        if not config.page_numbers:
            return
        if config.start_page:
            start = node("pgNumType", start=config.start_page)
            section._sectPr.insert_element_before(start, "w:cols", "w:formProt", "w:vAlign", "w:docGrid")
        footer = section.footer
        footer.is_linked_to_previous = False
        para = footer.paragraphs[0]
        para.style = "Footer"
        self._number_field(para, config.number_pattern, r"PAGE \* ARABIC", config.start_page or "")

    @contextmanager
    def _bookmark(self, paragraph, key, *, literal=False):
        if key is None:
            yield
            return
        self.bookmark_id += 1
        identifier = self.bookmark_id
        name = key if literal else bookmark_name(key)
        paragraph._p.append(node("bookmarkStart", id=identifier, name=name))
        yield
        paragraph._p.append(node("bookmarkEnd", id=identifier))

    def _source_mark(self, paragraph, location, kind):
        return self._bookmark(
            paragraph, source_bookmark(self.source_indices[location.path], location.line, kind), literal=True
        )

    def _blocks(self, blocks, quote=0, depth=0, *, following=None):
        for index, block in enumerate(blocks):
            if isinstance(block, Break) and block.page:
                next_block = blocks[index + 1] if index + 1 < len(blocks) else following
                # A heading break and a preceding source break represent one transition.
                if isinstance(next_block, Heading) and self._heading_break(next_block):
                    continue
            if isinstance(block, Heading):
                self._heading(block)
            elif isinstance(block, Paragraph):
                self._paragraph(block, quote, depth)
            elif isinstance(block, Quote):
                self._blocks(block.blocks, quote + 1, depth)
            elif isinstance(block, ListBlock):
                self._list(block, quote, depth)
            elif isinstance(block, CaptionedBlock):
                self._captioned(block, quote, depth)
            elif isinstance(block, Break):
                self._break(block, quote, depth)
            elif isinstance(block, Equation):
                self._equation(block)
            elif isinstance(block, Bibliography):
                self._references(block)
            else:
                raise TypeError(f"Unexpected block {type(block).__name__}")

    def _paragraph(self, block, quote, depth):
        style = style_names.paragraph_style(depth, quote)
        para = self.doc.add_paragraph(style=style)
        self._context_indent(para, quote, depth)
        with self._source_mark(para, block.location, "p"):
            self._inlines(para, block.content)

    def _context_indent(self, para, quote, depth):
        quote_indent = quote * self.profile.quotes.indent_cm
        if quote or depth:
            para.paragraph_format.left_indent = Cm(quote_indent + depth * self.profile.lists.indent_cm)
        if quote:
            para.paragraph_format.right_indent = Cm(quote_indent)

    def _heading(self, block):
        name = heading_style(block, self.in_front)
        heading_variant(self.doc, block.level, name)
        para = self.doc.add_paragraph(style=name)
        previous = para._p.getprevious()
        already_new_page = previous is None or previous.find("./" + qn("w:pPr") + "/" + qn("w:sectPr")) is not None
        if already_new_page and self._heading_break(block):
            para.paragraph_format.page_break_before = False
        elif block.page_break_before is not None:
            para.paragraph_format.page_break_before = block.page_break_before
        if self.heading_num is not None and not self.in_front:
            if block.number:
                attach_numbering(para, self.heading_num, block.level - 1)
            else:
                attach_numbering(para, 0, level=None)
        anchor = self.ready.semantics.heading_anchors[block.location]
        with self._source_mark(para, block.location, "h"), self._bookmark(para, anchor):
            self._inlines(para, block.content, bold=self.profile.headings.bold)

    def _heading_break(self, block):
        if block.page_break_before is not None:
            return block.page_break_before
        return self.profile.headings.levels[block.level - 1].page_break_before

    def _list(self, block, quote, depth):
        config = self.profile.lists
        quote_indent = quote * self.profile.quotes.indent_cm
        key = (block.ordered, quote)
        if key not in self.list_definitions:
            levels = []
            for index in range(1, 10):
                label = config.ordered_pattern.replace("{n}", f"%{index}") if block.ordered else config.bullet
                levels.append(
                    Level(
                        "decimal" if block.ordered else "bullet",
                        label,
                        "tab",
                        left=Cm(quote_indent + index * config.indent_cm).twips,
                        hanging=Cm(config.hanging_cm).twips,
                    )
                )
            body = self.profile.body
            self.list_definitions[key] = self.numbering.define(levels, body.font, body.east_asia_font)
        number = self.numbering.instance(
            self.list_definitions[key], depth=depth, start=block.start if block.ordered else None
        )
        for item in block.items:
            para = self.doc.add_paragraph(style=style_names.LIST)
            attach_numbering(para, number, depth)
            if quote:
                para.paragraph_format.right_indent = Cm(quote_indent)
            if item and isinstance(item[0], Paragraph):
                self._inlines(para, item[0].content)
                item = item[1:]
            self._blocks(item, quote, depth + 1)

    def _break(self, block, quote, depth):
        para = self.doc.add_paragraph(style=style_names.QUOTE)
        self._context_indent(para, quote, depth)
        if block.page:
            para.add_run().add_break(WD_BREAK.PAGE)
        else:
            config = self.profile.rules
            border = node("pBdr")
            border.append(
                node("bottom", val="single", sz=round(config.width_pt * 8), space=1, color=config.color.upper())
            )
            para._p.get_or_add_pPr().insert_element_before(border, "w:spacing", "w:ind", "w:jc")

    def _inlines(self, para, content, *, parent=None, bold=False, italic=False, hyperlink=False):
        for span in content:
            kind = span.kind
            if kind in {"strong", "em"}:
                self._inlines(
                    para,
                    span.children,
                    parent=parent,
                    bold=bold or kind == "strong",
                    italic=italic or kind == "em",
                    hyperlink=hyperlink,
                )
            elif kind == "link":
                target = self.ready.semantics.link_targets[span]
                link = node("hyperlink")
                if target.internal:
                    link.set(qn("w:anchor"), bookmark_name(target.value))
                elif target.value:
                    rel = para.part.relate_to(target.value, RELATIONSHIP_TYPE.HYPERLINK, is_external=True)
                    link.set(qn("r:id"), rel)
                self._container(para, parent).append(link)
                self._inlines(para, span.children, parent=link, bold=bold, italic=italic, hyperlink=True)
            elif kind == "math":
                self._container(para, parent).append(self._math(span.text, bold))
            else:
                if kind == "ref":
                    reference = self.ready.semantics.targets[span.text]
                    switch = r" \r" if reference.kind.sequence is None else ""
                    instruction = f"REF {reference.bookmark}{switch} \\h"
                    # Word omits one final ASCII period from a list number in REF results.
                    label = reference.display
                    cached = label.removesuffix(".") if switch else label
                    runs = [field(para, instruction, cached, parent)]
                    if cached != label:
                        dot = para.add_run(".")
                        if parent is not None:
                            parent.append(dot._r)
                        runs.append(dot)
                else:
                    run = para.add_run(span.text if kind != "break" else None)
                    if parent is not None:
                        parent.append(run._r)
                    if kind == "break":
                        run.add_break()
                    if kind == "code":
                        fonts(
                            run._r.get_or_add_rPr(),
                            self.profile.typography.code_font,
                            para.style.element.rPr.find(qn("w:rFonts")).get(qn("w:eastAsia")),
                        )
                    runs = [run]
                for run in runs:
                    if bold:
                        run.bold = True
                    if italic:
                        run.italic = True
                    if hyperlink:
                        run.font.underline = self.profile.typography.hyperlink_underline
                        run.font.color.rgb = rgb(self.profile.typography.hyperlink_color)

    @staticmethod
    def _container(para, parent):
        return para._p if parent is None else parent

    def _math(self, latex, bold=False):
        math = deepcopy(self.ready.resources.math[latex])
        typography = self.profile.typography
        style_math(math, bold=bold, text_font=self.profile.body.east_asia_font, math_font=typography.math_font)
        return math

    @staticmethod
    def _number_field(para, pattern, instruction, number):
        before, _, after = pattern.partition("{n}")
        if before:
            para.add_run(before)
        field(para, instruction, str(number))
        if after:
            para.add_run(after)

    def _captioned(self, block, quote, depth):
        target = self.ready.semantics.numbers.get(block.location)
        config = caption_settings(block, self.profile) if target else None

        def caption():
            assert target is not None
            if isinstance(block, CodeBlock):
                para = self._caption(target, block.caption, config)
                self._context_indent(para, quote, depth)
            else:
                self._caption(target, block.caption, config, block.location)

        if config and config.above:
            caption()
        below = config is not None and not config.above
        keep = config is not None and below and config.keep_with_object
        if isinstance(block, CodeBlock):
            # Leave the final code line's inherited pagination intact without a following caption.
            self._code(block, quote, depth, keep if below else None)
        elif isinstance(block, Figure):
            self._figure(block, keep)
        else:
            self._table(block, keep)
        if below:
            caption()

    def _caption(self, target: Target, text, config, location=None):
        para = self.doc.add_paragraph(style=target.kind.caption_style)
        para.paragraph_format.keep_with_next = config.keep_with_object and config.above
        mark = self._source_mark(para, location, "c") if location else self._bookmark(para, None)
        with mark:
            self._sequence_label(para, target)
            para.add_run(config.separator)
            self._inlines(para, text, bold=config.bold)
        return para

    def _new_table(self, rows, columns, style, config, borders, widths=None):
        body = self.doc.element.body
        # Word joins adjacent tables of the same style when it opens the file.
        if len(body) > 1 and body[-2].tag == qn("w:tbl"):
            spacer = self.doc.add_paragraph().paragraph_format
            spacer.space_before = spacer.space_after = Pt(0)
            spacer.line_spacing = Pt(1)
            spacer.first_line_indent = Pt(0)
        table = self.doc.add_table(rows=rows, cols=columns)
        table.style = style
        properties = table._tbl.tblPr
        self._table_margins(properties, config)
        if borders != "style":
            self._table_borders(properties, config, borders)
        if widths is not None:
            table.autofit = False
            for column, width in zip(table.columns, widths, strict=True):
                column.width = Cm(width)
            preferred = properties.find(qn("w:tblW"))
            preferred.set(qn("w:type"), "dxa")
            preferred.set(qn("w:w"), str(Cm(sum(widths)).twips))
        return table

    def _code(self, block, quote, depth, keep_caption):
        quote_indent = quote * self.profile.quotes.indent_cm
        left = quote_indent + depth * self.profile.lists.indent_cm
        width = self.profile.page.body_width - left - quote_indent
        if Cm(width).twips <= 0:
            left, width = 0, self.profile.page.body_width
        config = self.profile.code
        table = self._new_table(1, 1, CODE_TABLE_STYLE, config, "grid", (width,))
        table.alignment = WD_TABLE_ALIGNMENT.LEFT
        properties = table._tbl.tblPr
        if left:
            indent = node("tblInd", type="dxa", w=Cm(left).twips)
            properties.insert_element_before(indent, "w:tblBorders", "w:tblLayout", "w:tblCellMar", "w:tblLook")

        cell = table.cell(0, 0)
        cell.width = Cm(width)
        cell._tc.get_or_add_tcPr().append(node("shd", val="clear", fill=config.fill_color.upper()))
        first, *rest = block.text.split("\n")
        para = cell.paragraphs[0]
        para.style = style_names.CODE
        para.add_run(first)
        for line in rest:
            para = cell.add_paragraph(line, style_names.CODE)
        if keep_caption is not None:
            para.paragraph_format.keep_with_next = keep_caption

    def _sequence_label(self, para, target: Target):
        with self._bookmark(para, target.bookmark, literal=True):
            instruction = f"SEQ {target.kind.sequence} \\* ARABIC"
            self._number_field(para, target.pattern, instruction, target.number)

    def _figure(self, block, keep_caption):
        para = self.doc.add_paragraph(style=style_names.FIGURE)
        para.paragraph_format.keep_with_next = keep_caption
        with self._source_mark(para, block.location, "f"):
            run = para.add_run()
            config = self.profile.figures
            if block.path:
                # A cover logo is already present by the first figure. Subsequent drawings
                # in this story all come through this method, including front chapters.
                if self._drawing_id is None:
                    self._drawing_id = run.part.next_id
                shape = self.ready.resources.images[block.location].insert(run, drawing_id=self._drawing_id)
                self._drawing_id += 1
                if block.alt:
                    shape._inline.docPr.set("descr", block.alt)
            else:
                run.text = config.placeholder
                run.font.color.rgb = rgb(config.placeholder_color)

    def _table(self, block, keep_caption):
        config = self.profile.tables
        table = self._new_table(
            len(block.rows), len(block.alignments), config.style, config, config.borders, block.widths_cm
        )
        table.alignment = _TABLE_ALIGNMENTS[config.alignment]
        if block.widths_cm is None:
            table.autofit = config.autofit

        keep = config.keep_together if block.keep_together is None else block.keep_together
        merge = config.merge_first_column if block.merge_first_column is None else block.merge_first_column
        cells = []
        for index, (row, source) in enumerate(zip(table.rows, block.rows, strict=True)):
            trpr = row._tr.get_or_add_trPr()
            trpr.insert_element_before(
                node("cantSplit", val="off" if config.split_rows else "on"), "w:trHeight", "w:tblHeader"
            )
            if index == 0 and config.repeat_header:
                trpr.append(node("tblHeader"))
            row_cells = row.cells
            cells.append(row_cells)
            keep_with_next = keep_caption if index + 1 == len(block.rows) else keep
            for column, (cell, spans) in enumerate(zip(row_cells, source, strict=True)):
                cell.vertical_alignment = _VERTICAL_ALIGNMENTS[config.vertical_alignment]
                if block.widths_cm is not None:
                    cell.width = Cm(block.widths_cm[column])
                para = cell.paragraphs[0]
                para.style = style_names.TABLE_TEXT
                alignment = block.alignments[column]
                if alignment:
                    para.alignment = ALIGNMENTS[alignment]
                if keep_with_next:
                    para.paragraph_format.keep_with_next = True
                if index == 0 and column == 0:
                    with self._source_mark(para, block.location, "t"):
                        self._inlines(para, spans, bold=config.header_bold)
                else:
                    self._inlines(para, spans, bold=index == 0 and config.header_bold)
        if merge:
            self._merge_table_groups(block, cells)

    @staticmethod
    def _table_margins(properties, config):
        margins = node("tblCellMar")
        for side, width in (
            ("top", config.padding_y_cm),
            ("left", config.padding_x_cm),
            ("bottom", config.padding_y_cm),
            ("right", config.padding_x_cm),
        ):
            margins.append(node(side, w=Cm(width).twips, type="dxa"))
        properties.insert_element_before(margins, "w:tblLook")

    @staticmethod
    def _table_borders(properties, config, mode):
        borders = node("tblBorders")
        for side in ("top", "left", "bottom", "right", "insideH", "insideV"):
            enabled = mode == "grid" or (mode == "horizontal" and side in {"top", "bottom", "insideH"})
            edges = {"val": "single", "sz": round(config.border_width_pt * 8), "color": config.border_color.upper()}
            borders.append(node(side, **(edges if enabled else {"val": "nil"})))
        properties.insert_element_before(borders, "w:shd", "w:tblLayout", "w:tblCellMar", "w:tblLook")

    @staticmethod
    def _merge_table_groups(block, cells):
        start = None
        for index in range(1, len(block.rows)):
            if block.rows[index][0]:
                if start is not None and index > start + 1:
                    cells[start][0].merge(cells[index - 1][0])
                start = index
        if start is not None and len(block.rows) > start + 1:
            cells[start][0].merge(cells[-1][0])

    def _equation(self, block):
        para = self.doc.add_paragraph(style=style_names.EQUATION)
        target = self.ready.semantics.numbers.get(block.location)
        config = self.profile.equations
        if target is None:
            para.alignment = ALIGNMENTS[config.alignment]
            para._p.append(self._math(block.latex))
            return
        width = self.profile.page.body_width
        tabs = para.paragraph_format.tab_stops
        if config.number_side == "left":
            self._sequence_label(para, target)
        if config.alignment != "left":
            centered = config.alignment == "center"
            tabs.add_tab_stop(
                Cm(width / 2 if centered else width), WD_TAB_ALIGNMENT.CENTER if centered else WD_TAB_ALIGNMENT.RIGHT
            )
            para.add_run().add_tab()
        para._p.append(self._math(block.latex))
        if config.number_side == "right":
            tabs.add_tab_stop(Cm(width), WD_TAB_ALIGNMENT.RIGHT)
            para.add_run().add_tab()
            self._sequence_label(para, target)

    def _references(self, bibliography):
        config = self.profile.references
        heading = config.heading.strip()
        if heading:
            para = self.doc.add_paragraph(style=REFERENCES_HEADING)
            with self._source_mark(para, bibliography.location, "h"):
                para.add_run(heading)
            para.paragraph_format.page_break_before = config.new_page
        indent = Cm(config.indent_cm).twips
        level = Level(
            "decimal",
            config.number_pattern.replace("{n}", "%1"),
            "tab",
            left=indent,
            hanging=indent,
            size_pt=config.size_pt,
        )
        definition = self.numbering.define([level], config.font, config.east_asia_font)
        number = self.numbering.instance(definition, start=1)
        for index, entry in enumerate(bibliography.entries):
            para = self.doc.add_paragraph(style=style_names.REFERENCES)
            attach_numbering(para, number)
            if not heading and index == 0 and config.new_page:
                para.paragraph_format.page_break_before = True
            with self._bookmark(para, entry.key):
                para.add_run(entry.text)
