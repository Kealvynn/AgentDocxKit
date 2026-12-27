"""Resolve references and collect resource requests without opening any assets."""

import re
from collections import Counter
from dataclasses import dataclass
from pathlib import Path
from types import MappingProxyType
from urllib.parse import unquote, urlsplit

from docx.shared import Cm

from agentdocxkit.diagnostics import Diagnostic, Location
from agentdocxkit.domain.conventions import MAX_TABLE_CELLS
from agentdocxkit.domain.layout import Profile
from agentdocxkit.domain.model import (
    Bibliography,
    Block,
    CaptionedBlock,
    Equation,
    Figure,
    Heading,
    Inline,
    ListBlock,
    Manuscript,
    NumberedBlock,
    Paragraph,
    Table,
    walk_blocks,
)
from agentdocxkit.domain.numbered import NUMBERED_BLOCKS
from agentdocxkit.domain.project import Cover, MinimalCover, document_title
from agentdocxkit.domain.semantics import Formula, LinkTarget, ResourceRequest, Semantics, Target
from agentdocxkit.inputs import URI_SCHEME

_SPACE_OR_PUNCTUATION = re.compile(r"[^\w\s-]", re.UNICODE)
_LITERAL_CITATION = re.compile(r"\[\d{1,4}(?:\s*[,，、–-]\s*\d{1,4})*\]")


@dataclass(frozen=True)
class Analysis:
    semantics: Semantics
    requests: tuple[ResourceRequest, ...]
    diagnostics: tuple[Diagnostic, ...]


def analyze(manuscript: Manuscript, profile: Profile, *, cover: Cover | None, complete: bool) -> Analysis:
    return _Analyzer(manuscript, profile).run(cover, complete)


def _inline_text(content: tuple[Inline, ...]) -> str:
    return "".join(_inline_text(span.children) if span.children else span.text for span in content)


class _Analyzer:
    def __init__(self, manuscript: Manuscript, profile: Profile):
        self.source = manuscript
        self.profile = profile
        self.numbers: dict[Location, Target] = {}
        self.targets: dict[str, Target] = {}
        self.heading_anchors: dict[Location, str] = {}
        self.toc_entries: list[tuple[int, Heading | Bibliography]] = []
        self.links: list[Inline] = []
        self.link_targets: dict[Inline, LinkTarget] = {}
        self.references: list[Inline] = []
        self.diagnostics: list[Diagnostic] = []
        self.counts: Counter[str] = Counter()
        self.seen_keys: dict[str, Location] = {}
        self.source_numbers = {path: index for index, path in enumerate(manuscript.sources, 1)}
        self.anchors: dict[Path, dict[str, str]] = {path: {} for path in manuscript.sources}
        self.requests: list[ResourceRequest] = []

    def finish(self) -> Analysis:
        semantics = Semantics(
            numbers=MappingProxyType(self.numbers),
            targets=MappingProxyType(self.targets),
            heading_anchors=MappingProxyType(self.heading_anchors),
            toc_entries=tuple(self.toc_entries),
            links=tuple(self.links),
            link_targets=MappingProxyType(self.link_targets),
            references=tuple(self.references),
        )
        return Analysis(semantics, tuple(self.requests), tuple(self.diagnostics))

    def run(self, cover: Cover | None, complete: bool) -> Analysis:
        source = self.source
        if len(document_title(source, cover)) > 255:
            minimal = isinstance(cover, MinimalCover)
            origin = source.path if minimal else source.chapters[0].path
            self.error(
                Location(origin, None if minimal else 1),
                "Word document titles cannot exceed 255 characters",
                "TITLE_TOO_LONG",
            )
        blocks = source.blocks
        front = {chapter.path for chapter in source.front_chapters}
        contents = self.profile.contents
        refs = self.profile.references
        previous_heading = 0
        for index, block in enumerate(blocks):
            in_front = block.location.path in front
            if isinstance(block, Bibliography) and (in_front or (complete and index != len(blocks) - 1)):
                self.error(block.location, "Only one bibliography is allowed, at the end of the document")
            if isinstance(block, Heading):
                if block.level > len(self.profile.headings.levels):
                    self.error(
                        block.location, f"The layout defines only {len(self.profile.headings.levels)} heading levels"
                    )
                elif complete and not in_front and block.number and self.profile.headings.numbering != "none":
                    if block.level > previous_heading + 1:
                        self.error(block.location, "Numbered headings must start at level one and cannot skip levels")
                    previous_heading = block.level
                self.heading_anchor(block)
                if block.in_toc(front=in_front) and contents.first_level <= block.level <= contents.last_level:
                    self.toc_entries.append((block.level, block))
            elif isinstance(block, Bibliography) and refs.heading.strip() and refs.toc_level:
                # The explicit TOC style mapping is independent of the heading range.
                self.toc_entries.append((refs.toc_level, block))
            for child, depth, _ in walk_blocks((block,)):
                self.block(child, depth)
        if complete and contents.enabled and not self.toc_entries:
            self.error(
                Location(source.path),
                f"No eligible TOC entries at heading levels {contents.first_level}–{contents.last_level}",
                "TOC_EMPTY",
                "Check heading toc attributes, TOC levels and bibliography settings, or disable the TOC.",
            )
        for span in self.references:
            if complete and span.text not in self.targets:
                self.error(
                    span.location,
                    f"Unknown cross-reference target: {span.text}",
                    "REFERENCE_NOT_FOUND",
                    "Check the ID and corresponding figure, table, equation, code listing or reference.",
                )
        for span in self.links:
            self.link(span, complete)
        return self.finish()

    def error(self, location: Location, message: str, code="DOCUMENT_INVALID", hint=None) -> None:
        self.diagnostics.append(Diagnostic(location, message, code, hint))

    def warning(self, location: Location, message: str, code: str, hint: str) -> None:
        self.diagnostics.append(Diagnostic(location, message, code, hint, severity="warning"))

    def target(self, block: NumberedBlock, numbered: bool) -> None:
        kind = NUMBERED_BLOCKS[type(block)]
        location = getattr(block, "attributes_location", None) or block.location
        if block.key:
            previous = self.seen_keys.setdefault(block.key, location)
            if previous != location:
                self.error(location, f"Duplicate ID {block.key}, first seen at {previous}", "DUPLICATE_ID")
            if not numbered:
                hint = (
                    "Enable equation numbering or remove the ID."
                    if isinstance(block, Equation)
                    else "Add a caption to this block."
                )
                self.error(location, f"Blocks with IDs must support numbering: {block.key}", "NUMBER_REQUIRED", hint)
        if numbered:
            self.counts[kind.prefix] += 1
            settings = kind.settings(self.profile)
            target = Target(kind, self.counts[kind.prefix], block.key, settings.number_pattern)
            self.numbers[block.location] = target
            if block.key:
                self.targets.setdefault(block.key, target)

    def block(self, block: Block, list_depth: int = 0) -> None:
        if isinstance(block, Paragraph):
            self.inlines(block.content)
        elif isinstance(block, ListBlock):
            if list_depth >= 9:
                self.error(block.location, "Word lists support at most nine levels")
        elif isinstance(block, CaptionedBlock):
            self.target(block, bool(block.caption))
            if isinstance(block, Table):
                self.table(block)
            else:
                self.inlines(block.caption)
            if isinstance(block, Figure):
                self.requests.append(block)
        elif isinstance(block, Equation):
            self.target(block, block.number)
            self.requests.append(Formula(block.latex, block.location))
        elif isinstance(block, Bibliography):
            for entry in block.entries:
                self.target(entry, True)

    def inlines(self, content: tuple[Inline, ...], *, review_literals: bool = True) -> None:
        for span in content:
            if span.kind == "ref":
                self.references.append(span)
            elif span.kind == "math":
                self.requests.append(Formula(span.text, span.location))
            elif span.kind == "link":
                self.links.append(span)
            elif span.kind == "text" and review_literals:
                citations = dict.fromkeys(_LITERAL_CITATION.findall(span.text))
                if citations:
                    self.warning(
                        span.location,
                        f"Possible manual citations: {', '.join(citations)}",
                        "LITERAL_CITATION",
                        "Use [@ref:key] for citations.",
                    )
            if span.children:
                self.inlines(span.children, review_literals=review_literals and span.kind != "link")

    def table(self, block: Table) -> None:
        if len(block.alignments) > MAX_TABLE_CELLS:
            self.error(
                block.location,
                f"Table has {len(block.alignments)} columns. Word allows {MAX_TABLE_CELLS} cells per row.",
                "TABLE_TOO_WIDE",
                "Split by column and retain identifying columns in each table.",
            )
        widths = block.widths_cm
        if widths is not None:
            location = block.attributes_location or block.location
            if len(widths) != len(block.alignments) or any(not 0 < width < float("inf") for width in widths):
                self.error(location, "Provide one positive width per column")
            elif sum(widths) > self.profile.page.body_width + 1e-8:
                self.error(location, "Combined column widths exceed the text area")
            elif any(Cm(width).twips < 1 for width in widths):
                self.error(location, "Converted column width must be at least one twip", "TABLE_WIDTH_TOO_SMALL")
        # Resolve references in the order they appear in the document.
        above = self.profile.table_caption.above
        if above:
            self.inlines(block.caption)
        for row in block.rows:
            for cell in row:
                self.inlines(cell)
        if not above:
            self.inlines(block.caption)

    def heading_anchor(self, block: Heading) -> None:
        title = _SPACE_OR_PUNCTUATION.sub("", _inline_text(block.content).strip().casefold())
        slug = re.sub(r"\s+", "-", title) or "heading"
        anchor = slug
        suffix = 1
        anchors = self.anchors[block.location.path]
        while anchor in anchors:
            anchor = f"{slug}-{suffix}"
            suffix += 1
        key = f"heading:{self.source_numbers[block.location.path]}:{anchor}"
        anchors[anchor] = key
        self.heading_anchors[block.location] = key

    def link(self, span: Inline, complete: bool) -> None:
        href = span.text
        if not href:
            self.error(span.location, "Missing link target", "LINK_INVALID")
            return
        if URI_SCHEME.match(href) or href.startswith("//"):
            self.link_targets[span] = LinkTarget(href)
            return
        try:
            parts = urlsplit(href)
            path = (span.location.path.parent / unquote(parts.path)).resolve() if parts.path else span.location.path
            if href.startswith("#") or (parts.fragment and not parts.query and path in self.anchors):
                fragment = unquote(parts.fragment)
                anchor = self.anchors[path].get(fragment)
                if anchor is None and complete:
                    hint = "Use #heading-id locally or a relative link such as [text](chapter2.md#heading-id)"
                    matches = [chapter for chapter, anchors in self.anchors.items() if fragment in anchors]
                    if len(matches) == 1:
                        try:
                            relative = matches[0].relative_to(span.location.path.parent, walk_up=True)
                        except ValueError:  # A chapter on another Windows drive has no relative path.
                            pass
                        else:
                            hint = f"Try [text](<{relative.as_posix()}#{fragment}>) for a cross-chapter link"
                    display = "".join(c if c.isprintable() else repr(c)[1:-1] for c in unquote(href))
                    self.error(span.location, f"Heading target not found: {display}", "HEADING_NOT_FOUND", hint)
                elif anchor is not None:
                    self.link_targets[span] = LinkTarget(anchor, internal=True)
                return
            url = path.absolute().as_uri()
        except (OSError, RuntimeError, ValueError):
            self.error(span.location, f"Invalid relative link: {href}", "LINK_INVALID")
            return
        suffix = (f"?{parts.query}" if parts.query else "") + (f"#{parts.fragment}" if parts.fragment else "")
        self.link_targets[span] = LinkTarget(url + suffix)
