"""Parse CommonMark and the report source extensions into a document model."""

import re
import tomllib
from collections.abc import Callable
from dataclasses import dataclass, field, replace
from pathlib import Path

from markdown_it import MarkdownIt
from markdown_it.common.utils import mdTrim
from markdown_it.rules_block.table import escapedSplit
from markdown_it.token import Token

from agentdocxkit.diagnostics import Diagnostic, Location, toml_error_line
from agentdocxkit.domain.model import (
    Bibliography,
    Block,
    Break,
    Chapter,
    CodeBlock,
    Equation,
    Figure,
    Heading,
    Inline,
    ListBlock,
    Paragraph,
    Quote,
    Reference,
    Table,
)
from agentdocxkit.domain.numbered import NUMBERED_BLOCKS
from agentdocxkit.inputs import INVALID_XML

KEY = r"[a-z][a-z0-9_-]*"
_PREFIXES = "|".join(kind.prefix for kind in NUMBERED_BLOCKS.values())
IDENTIFIER = re.compile(rf"(?:{_PREFIXES}):{KEY}")
_ENTRY = re.compile(rf"-\s+\{{#(ref:{KEY})\}}(?:\s+(.+))?")
_ATTRIBUTES: dict[type, dict[str, type]] = {
    Heading: {"number": bool, "toc": bool, "page_break_before": bool},
    Figure: {"id": str, "caption": str, "width_cm": float},
    Table: {"id": str, "caption": str, "widths_cm": list, "keep_together": bool, "merge_first_column": bool},
    Equation: {"id": str, "number": bool},
    CodeBlock: {"id": str, "caption": str},
}


@dataclass
class _LinkContext:
    validate: Callable[[str], bool]
    inline_line: int = 1
    position: tuple[int, str, int] = (1, "", 0)
    rejected: set[tuple[int, str]] = field(default_factory=set)

    def accept(self, url: str) -> bool:
        if self.validate(url):
            return True
        base, text, pos = self.position
        self.rejected.add((base + text.count("\n", 0, pos), url))
        return False


def _extensions(state, start: int, end: int, silent: bool) -> bool:
    if state.sCount[start] - state.blkIndent >= 4:
        return False

    def line(index: int) -> str:
        return state.src[state.bMarks[index] + state.tShift[index] : state.eMarks[index]]

    if not silent:
        state.env["links"].position = (start + 1, "", 0)
    value = line(start).strip()
    delimiters = {
        "$$": ("report_equation", "$$"),
        "::: references": ("report_references", ":::"),
    }
    if start == 0 and state.level == 0:
        delimiters["+++"] = ("report_metadata", "+++")
    if value in delimiters:
        if silent:
            return True
        kind, closing = delimiters[value]
        stop = start + 1
        while stop < end and state.sCount[stop] >= state.blkIndent and line(stop).strip() != closing:
            stop += 1
        closed = stop < end and state.sCount[stop] >= state.blkIndent and line(stop).strip() == closing
        token = state.push(kind, "", 0)
        token.content = state.getLines(start + 1, stop, state.blkIndent, False)
        token.meta["closed"] = closed
        state.line = stop + int(closed)
    elif value.startswith("{:") or value == "{{page-break}}":
        if silent:
            return True
        kind = "report_break" if value == "{{page-break}}" else "report_attributes"
        token = state.push(kind, "", 0)
        token.content = value
        state.line = start + 1
    else:
        return False
    token.map = [start, state.line]
    return True


_INLINE_DISPLAY = re.compile(r"\$\$(?:[^$\\\n]|\\[^\n])*\$\$")


def _inline_extension(state, silent: bool) -> bool:
    start = state.pos
    source = state.src
    if source[start] in "![<":
        # validateLink receives only a normalized URL. Keep the source position
        # before markdown-it falls back to literal text for a rejected destination.
        state.env["links"].position = (state.env["links"].inline_line, source, start)
    if source.startswith("[@", start):
        end = source.find("]", start + 2, state.posMax)
        if end < 0 or "\n" in source[start:end]:
            if not silent:
                token = state.push("report_inline_error", "", 0)
                token.content = "Missing closing ] in cross-reference"
                token.meta["line_offset"] = source.count("\n", 0, start)
            state.pos = start + 2
            return True
        kind = "report_ref"
        value = source[start + 2 : end]
    elif source[start] == "$":
        end = start + 1
        while end < state.posMax and source[end] not in "$\n":
            end += 2 if source[end] == "\\" and end + 1 < state.posMax else 1
        if end < state.posMax and source[end] == "$" and end > start + 1:
            kind = "report_math"
            value = source[start + 1 : end]
        else:
            kind = "report_inline_error"
            value = "Pair inline $ delimiters and put each display $$ on a separate line"
            end = start
            if source.startswith("$$", start):
                # Consume one malformed display expression, never the next line.
                pair = _INLINE_DISPLAY.match(source, start, state.posMax)
                if pair:
                    snippet = pair.group()
                    value = (
                        f"Place each display $$ on its own line near {snippet[:40]}{'…' if len(snippet) > 40 else ''}"
                    )
                end = pair.end() - 1 if pair else start + 1
    else:
        return False
    if not silent:
        token = state.push(kind, "", 0)
        token.content = value
        token.meta["line_offset"] = source.count("\n", 0, start)
    state.pos = end + 1
    return True


def parse_chapter(path: Path, source: str) -> tuple[Chapter, list[Diagnostic]]:
    source = source.replace("\r\n", "\n").replace("\r", "\n")
    match = INVALID_XML.search(source)
    if match:
        location = Location(path, source.count("\n", 0, match.start()) + 1)
        return Chapter(path, ()), [
            Diagnostic(location, "Source contains control characters unsupported by Word", "MARKDOWN_INVALID")
        ]
    parser = MarkdownIt("commonmark", {"html": True}).enable("table")
    parser.block.ruler.before(
        "fence",
        "report_extensions",
        _extensions,
        {"alt": ["paragraph", "reference", "blockquote"]},
    )
    parser.inline.ruler.before("text", "report_inline_extension", _inline_extension)

    def parse_inlines(state):
        # Preserve each block's source line during the inline pass. Caption
        # fragments are parsed separately at the attribute line supplied below.
        for token in state.tokens:
            if token.type != "inline":
                continue
            if not state.inlineMode:
                state.env["links"].inline_line = token.map[0] + 1
            token.children = state.md.inline.parse(token.content, state.md, state.env, [])

    parser.core.ruler.at("inline", parse_inlines)
    links = _LinkContext(parser.validateLink)
    parser.validateLink = links.accept  # type: ignore[method-assign]  # markdown-it instance hook
    builder = _Builder(path, source, parser, {"links": links})
    chapter = builder.build()
    for line, url in sorted(links.rejected):
        builder.error(Location(path, line), f"Unsupported image or link URL: {url}")
    return chapter, builder.diagnostics


class _Builder:
    def __init__(self, path: Path, source: str, parser: MarkdownIt, env):
        self.path = path
        self.lines = source.split("\n")
        self.parser = parser
        self.env = env
        self.tokens = parser.parse(source, self.env)
        self.index = 0
        self.diagnostics: list[Diagnostic] = []
        # markdown-it silently skips the remainder of an over-deep container.
        for token in self.tokens:
            if (
                token.nesting == 1
                and token.level + 1 >= parser.options.maxNesting
                and token.type in {"blockquote_open", "list_item_open", "ordered_list_open", "bullet_list_open"}
            ):
                self.error(
                    self.location(token), "Markdown nesting too deep. Reduce list or quote nesting.", "MARKDOWN_DEPTH"
                )
                self.tokens = []
                break

    def next(self) -> Token:
        token = self.tokens[self.index]
        self.index += 1
        return token

    def at(self, kind: str) -> bool:
        return self.index < len(self.tokens) and self.tokens[self.index].type == kind

    def location(self, token: Token, fallback: Location | None = None) -> Location:
        return Location(self.path, token.map[0] + 1) if token.map else (fallback or Location(self.path, 1))

    def error(self, location: Location, message: str, code="MARKDOWN_INVALID", hint=None) -> None:
        self.diagnostics.append(Diagnostic(location, message, code, hint))

    def build(self) -> Chapter:
        title = subtitle = ""
        if self.at("report_metadata"):
            token = self.next()
            location = self.location(token)
            data = self._toml(token, location)
            for key, value in data.items():
                if key not in {"title", "subtitle"} or not isinstance(value, str):
                    self.error(location, f"Invalid metadata key: {key}")
                elif INVALID_XML.search(value):
                    self.error(location, f"Metadata {key} contains control characters unsupported by Word")
                else:
                    # TOML escapes can reintroduce CRLF after source normalization.
                    text = value.strip().replace("\r\n", "\n").replace("\r", "\n")
                    if key == "title":
                        title = text
                    else:
                        subtitle = text
        blocks = self.blocks(None, 0)
        return Chapter(self.path, blocks, title, subtitle)

    def _toml(self, token: Token, location: Location) -> dict:
        if not token.meta["closed"]:
            self.error(location, "Missing closing +++ for metadata")
            return {}
        try:
            return tomllib.loads(token.content)
        except tomllib.TOMLDecodeError as error:
            line = (location.line or 1) + toml_error_line(error, token.content)
            self.error(Location(self.path, line), f"Invalid metadata TOML: {error}")
            return {}

        except (ValueError, RecursionError) as error:
            self.error(location, f"Metadata exceeds parser limits: {error}")
            return {}

    def blocks(self, closing: str | None, depth: int) -> tuple[Block, ...]:
        result = []
        attach_end = None
        while self.index < len(self.tokens):
            token = self.next()
            if token.type == closing:
                break
            location = self.location(token)
            if token.type == "report_attributes":
                if attach_end is None:
                    self.error(
                        location, "Attributes must follow a heading, figure, table, display equation or code block"
                    )
                elif token.map and token.map[0] <= attach_end:
                    self.error(
                        location,
                        "Leave a blank line between attributes and the preceding heading, figure, table, display equation or code block",
                    )
                else:
                    result[-1] = self.attributes(token, result[-1], location)
                attach_end = None
                continue
            block = self.block(token, location, depth)
            attach_end = token.map[1] if token.map and type(block) in _ATTRIBUTES else None
            if block is not None:
                result.append(block)
        return tuple(result)

    def block(self, token: Token, location: Location, depth: int) -> Block | None:
        kind = token.type
        if kind in {"paragraph_open", "heading_open"}:
            inline = self.next()
            self.next()  # paragraph_close / heading_close
            if kind == "heading_open":
                if depth:
                    self.error(location, "Headings must be top-level blocks")
                content = self.inlines(inline.children or [], location)
                if not _visible(content):
                    self.error(location, "Empty heading")
                return Heading(location, content, int(token.tag[1:]))
            tokens = inline.children or []
            visible = [child for child in tokens if child.type != "text" or child.content.strip()]
            if len(visible) == 1 and visible[0].type == "image":
                if depth:
                    self.error(location, "Images require separate top-level paragraphs")
                image = visible[0]
                if any(t.type.startswith("report_") for t in image.children or []):
                    self.error(location, "Use plain alt text. Move equations or cross-references into the caption.")
                alt = _plain_alt(image.children or []).strip()
                return Figure(location, str(image.attrGet("src") or ""), alt)
            content = self.inlines(tokens, location)
            return Paragraph(location, content) if _visible(content) else None
        if kind == "blockquote_open":
            children = self.blocks("blockquote_close", depth + 1)
            if not children:
                self.error(location, "Empty block quote")
            return Quote(location, children)
        if kind in {"bullet_list_open", "ordered_list_open"}:
            items = []
            while self.at("list_item_open"):
                item = self.next()
                children = self.blocks("list_item_close", depth + 1)
                if not children:
                    self.error(self.location(item, location), "Empty list item")
                items.append(children)
            self.next()  # list close
            start = token.attrGet("start")
            return ListBlock(location, kind == "ordered_list_open", 1 if start is None else int(start), tuple(items))
        if kind in {"code_block", "fence"}:
            return CodeBlock(location, token.content.removesuffix("\n"))
        if kind == "hr":
            return Break(location)
        if kind == "report_break":
            return Break(location, page=True)
        if kind == "report_equation":
            if depth:
                self.error(location, "Display equations must be top-level blocks")
            if not token.meta["closed"]:
                self.error(location, "Missing closing $$ for display equation")
            return Equation(location, token.content.strip())
        if kind == "report_references":
            if depth:
                self.error(location, "Move the bibliography outside quotes or lists to the top level")
            return self.references(token, location)
        if kind == "table_open":
            if depth:
                self.error(location, "Tables must be top-level blocks")
            return self.table(location)
        if kind == "html_block":
            self.error(location, "Raw HTML is unsupported")
        else:
            self.error(location, f"Unsupported Markdown block: {kind}")
        return None

    def inlines(self, tokens: list[Token], location: Location) -> tuple[Inline, ...]:
        parents: list[list[Inline]] = [[]]
        line = location.line
        for token in tokens:
            kind = token.type
            here = (
                Location(self.path, (location.line or 1) + token.meta["line_offset"])
                if (location.line is not None and "line_offset" in token.meta)
                else Location(self.path, line)
            )
            if kind in {"text", "code_inline"}:
                parents[-1].append(Inline("text" if kind == "text" else "code", here, token.content))
            elif kind in {"softbreak", "hardbreak"}:
                parents[-1].append(Inline("text" if kind == "softbreak" else "break", here, " "))
                if line is not None:
                    line += 1
            elif kind in {"em_open", "strong_open", "link_open"}:
                if len(parents) > 100:
                    self.error(here, "Inline nesting exceeds 100 levels", "MARKDOWN_DEPTH")
                    return ()
                value = str(token.attrGet("href") or "")
                parents[-1].append(Inline(kind.removesuffix("_open"), here, value))
                parents.append([])
            elif kind in {"em_close", "strong_close", "link_close"}:
                children = tuple(parents.pop())
                if kind == "link_close" and not _visible(children):
                    self.error(parents[-1][-1].location, "Links require visible text or an equation", "LINK_INVALID")
                parents[-1][-1] = replace(parents[-1][-1], children=children)
            elif kind == "report_math":
                parents[-1].append(Inline("math", here, token.content))
            elif kind == "report_ref":
                if IDENTIFIER.fullmatch(token.content):
                    parents[-1].append(Inline("ref", here, token.content))
                else:
                    self.error(here, f"Invalid cross-reference: [@{token.content}]")
            elif kind == "report_inline_error":
                self.error(here, token.content)
            elif kind == "html_inline":
                self.error(here, "Raw HTML is unsupported")
            elif kind == "image":
                self.error(here, "Images require separate paragraphs")
            else:
                self.error(here, f"Unsupported inline Markdown: {kind}")
        return tuple(parents[0])

    def table(self, location: Location) -> Table:
        rows = []
        alignments: list[str | None] = []
        row_location = location
        row: list[tuple[Inline, ...]] = []
        while not self.at("table_close"):
            token = self.next()
            if token.type == "tr_open":
                row = []
                row_location = self.location(token, location)
                if alignments and token.map:
                    # Use the same splitter as the GFM rule, before padded/truncated cells
                    # are projected into the fixed-width token stream.
                    columns = escapedSplit(mdTrim(self.lines[token.map[0]]))
                    if columns and not columns[0]:
                        columns.pop(0)
                    if columns and not columns[-1]:
                        columns.pop()
                    if len(columns) > len(alignments):
                        self.error(
                            row_location,
                            f"Row has {len(columns)} columns but the header has {len(alignments)}",
                            "TABLE_EXTRA_CELLS",
                            r"Match column counts. Escape pipes inside cells with \|.",
                        )
            elif token.type in {"th_open", "td_open"}:
                inline = self.next()
                row.append(self.inlines(inline.children or [], row_location))
                self.next()  # cell close
                if token.type == "th_open":
                    style = token.attrGet("style") or ""
                    alignments.append(str(style).removeprefix("text-align:") or None)
            elif token.type == "tr_close":
                rows.append(tuple(row))
        self.next()
        return Table(location, tuple(rows), tuple(alignments))

    def references(self, token: Token, location: Location) -> Bibliography:
        entries = []
        if not token.meta["closed"]:
            self.error(location, "Missing closing ::: for bibliography")
        for offset, line in enumerate(token.content.splitlines(), 1):
            if not line.strip():
                continue
            here = Location(self.path, (location.line or 1) + offset)
            match = _ENTRY.fullmatch(line.strip())
            if not match:
                self.error(here, "Use - {#ref:key} Reference text for each entry")
                continue
            if not match[2] or not match[2].strip():
                self.error(here, "Empty reference text")
                continue
            entries.append(Reference(here, match[1], match[2].strip()))
        if not entries:
            self.error(location, "Bibliography requires at least one entry")
        return Bibliography(location, tuple(entries))

    def attributes(self, token: Token, block: Block, location: Location) -> Block:
        try:
            data = tomllib.loads("attrs = {" + token.content[2:])["attrs"]
        except (KeyError, ValueError, RecursionError) as error:
            self.error(location, f"Invalid block attributes: {error}")
            return block
        options = _ATTRIBUTES[type(block)]
        updates = {}
        for key, value in data.items():
            expected = options.get(key)
            if expected is None:
                self.error(location, f"Unsupported block attribute: {key}")
                continue
            if expected is float:
                valid = type(value) in (int, float)
            elif expected is list:
                valid = isinstance(value, list) and all(type(item) in (int, float) for item in value)
            else:
                valid = type(value) is expected
            if not valid or (isinstance(value, str) and INVALID_XML.search(value)):
                self.error(location, f"Invalid value for block attribute {key}")
                continue
            if key == "id":
                assert isinstance(block, (Figure, Table, CodeBlock, Equation))
                prefix = NUMBERED_BLOCKS[type(block)].prefix
                if not IDENTIFIER.fullmatch(value) or not value.startswith(prefix + ":"):
                    self.error(location, f"Expected an ID with prefix {prefix}: and a lowercase ASCII key")
                    continue
                updates["key"] = value
            elif key == "caption":
                if "\n" in value or "\r" in value:
                    self.error(location, "Captions must fit on one line", "CAPTION_MULTILINE")
                    continue
                self.env["links"].inline_line = location.line
                tokens = self.parser.parseInline(value.strip(), self.env)[0].children or []
                updates[key] = self.inlines(tokens, location)
            else:
                updates[key] = tuple(value) if expected is list else value
        if "id" in options:
            updates["attributes_location"] = location
        return replace(block, **updates)


def _visible(spans: tuple[Inline, ...]) -> bool:
    return any(
        span.kind in {"math", "ref"} or (span.kind in {"text", "code"} and span.text.strip()) or _visible(span.children)
        for span in spans
    )


def _plain_alt(tokens: list[Token]) -> str:
    return "".join(_plain_alt(token.children) if token.children else token.content for token in tokens)
