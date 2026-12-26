"""Resolve references and load the resources needed by the Word renderer."""

import re
from collections import Counter
from dataclasses import dataclass, field
from pathlib import Path
from urllib.parse import unquote, urlsplit

from docx.shared import Cm

from .diagnostics import Diagnostic, Location
from .inputs import URI_SCHEME
from .model import (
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
from .numbered import NUMBERED_BLOCKS, NumberedKind, caption_settings
from .profiles import Profile
from .project import Cover, LayoutChecks, MinimalCover, Project
from .resources import PreparedResources, ResourceRequest, prepare_resources
from .word_xml import MAX_TABLE_CELLS, bookmark_name

_SPACE_OR_PUNCTUATION = re.compile(r"[^\w\s-]", re.UNICODE)
_LITERAL_CITATION = re.compile(r"\[\d{1,4}(?:\s*[,，、–-]\s*\d{1,4})*\]")


@dataclass(frozen=True)
class Target:
    kind: NumberedKind
    number: int
    key: str | None
    pattern: str

    @property
    def bookmark(self) -> str | None:
        # Public names also expose unkeyed numbered equations in Word's Bookmark picker.
        if self.kind is NUMBERED_BLOCKS[Equation]:
            return f"公式{self.number}"
        return bookmark_name(self.key) if self.key else None

    @property
    def display(self) -> str:
        return self.pattern.replace("{n}", str(self.number))


@dataclass(frozen=True)
class LinkTarget:
    value: str
    internal: bool = False


@dataclass(frozen=True)
class Semantics:
    numbers: dict[Location, Target] = field(default_factory=dict)
    targets: dict[str, Target] = field(default_factory=dict)
    heading_anchors: dict[Location, str] = field(default_factory=dict)
    toc_entries: list[tuple[int, Heading | Bibliography]] = field(default_factory=list)
    # Equal links share a destination. Rendering still visits each inline occurrence.
    links: list[Inline] = field(default_factory=list)
    link_targets: dict[Inline, LinkTarget] = field(default_factory=dict)
    references: list[Inline] = field(default_factory=list)


@dataclass(frozen=True)
class ReadyDocument:
    manuscript: Manuscript
    profile: Profile
    semantics: Semantics
    resources: PreparedResources
    cover: Cover | None
    layout_checks: LayoutChecks = LayoutChecks()
    profile_fingerprint: str = ""

    @property
    def title(self) -> str:
        return _title(self.manuscript, self.cover)


def _title(source: Manuscript, cover: Cover | None) -> str:
    return cover.title if isinstance(cover, MinimalCover) else source.title or ""


def validate(
    manuscript: Manuscript, profile: Profile, *, project: Project, complete: bool = True
) -> tuple[ReadyDocument, list[Diagnostic]]:
    analysis = _Analyzer(manuscript, profile)
    analysis.run(project.cover, complete)
    resources = prepare_resources(analysis.requests, profile, project, analysis.diagnostics)
    return ReadyDocument(
        manuscript, profile, analysis.semantics, resources, project.cover, project.layout_checks
    ), analysis.diagnostics


def _inline_text(content: tuple[Inline, ...]) -> str:
    return "".join(_inline_text(span.children) if span.children else span.text for span in content)


class _Analyzer:
    def __init__(self, manuscript: Manuscript, profile: Profile):
        self.source = manuscript
        self.profile = profile
        self.semantics = Semantics()
        self.diagnostics: list[Diagnostic] = []
        self.counts: Counter[str] = Counter()
        self.seen_keys: dict[str, Location] = {}
        self.source_numbers = {path: index for index, path in enumerate(manuscript.sources, 1)}
        self.anchors: dict[Path, dict[str, str]] = {path: {} for path in manuscript.sources}
        self.requests: list[ResourceRequest] = []

    def run(self, cover: Cover | None, complete: bool) -> None:
        source = self.source
        if len(_title(source, cover)) > 255:
            minimal = isinstance(cover, MinimalCover)
            origin = source.sources[0] if not minimal and source.sources else source.path
            self.error(Location(origin, None if minimal else 1), "Word 文档属性标题最多 255 个字符", "TITLE_TOO_LONG")
        blocks = source.blocks
        front = {chapter.path for chapter in source.front_chapters}
        contents = self.profile.contents
        refs = self.profile.references
        previous_heading = 0
        for index, block in enumerate(blocks):
            in_front = block.location.path in front
            if isinstance(block, Bibliography) and (in_front or (complete and index != len(blocks) - 1)):
                self.error(block.location, "全文只允许在末尾放置一个参考文献块")
            if isinstance(block, Heading):
                if block.level > len(self.profile.headings.levels):
                    self.error(block.location, f"所选版式只定义了 {len(self.profile.headings.levels)} 级标题")
                elif complete and not in_front and block.number and self.profile.headings.numbering != "none":
                    if block.level > previous_heading + 1:
                        self.error(block.location, "启用标题编号时须从一级标题开始并逐级展开")
                    previous_heading = block.level
                self.heading_anchor(block)
                include = bool(block.toc) if in_front else block.toc is not False
                if include and contents.first_level <= block.level <= contents.last_level:
                    self.semantics.toc_entries.append((block.level, block))
            elif isinstance(block, Bibliography) and refs.heading.strip() and refs.toc_level:
                # The explicit TOC style mapping is independent of the heading range.
                self.semantics.toc_entries.append((refs.toc_level, block))
            for child, depth in walk_blocks((block,)):
                self.block(child, depth)
        if complete and contents.enabled and not self.semantics.toc_entries:
            self.error(
                Location(source.path),
                f"目录没有可收录的条目（标题级别 {contents.first_level}–{contents.last_level}）",
                "TOC_EMPTY",
                "核对标题的 toc、目录级别和参考文献设置，或关闭目录。",
            )
        for span in self.semantics.references:
            if complete and span.text not in self.semantics.targets:
                self.error(
                    span.location,
                    f"找不到交叉引用目标：{span.text}",
                    "REFERENCE_NOT_FOUND",
                    "检查标识拼写及对应的图、表、公式、代码或文献。",
                )
        for span in self.semantics.links:
            self.link(span, complete)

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
                self.error(location, f"重复的标识 {block.key}，首次出现在 {previous}", "DUPLICATE_ID")
            if not numbered:
                hint = "启用公式编号，或移除其标识。" if isinstance(block, Equation) else "为此块添加 caption。"
                self.error(location, f"带标识的块须可编号：{block.key}", "NUMBER_REQUIRED", hint)
        if numbered:
            self.counts[kind.prefix] += 1
            settings = kind.settings(self.profile)
            target = Target(kind, self.counts[kind.prefix], block.key, settings.number_pattern)
            self.semantics.numbers[block.location] = target
            if block.key:
                self.semantics.targets.setdefault(block.key, target)

    def block(self, block: Block, list_depth: int = 0) -> None:
        if isinstance(block, Paragraph):
            self.inlines(block.content)
        elif isinstance(block, ListBlock):
            if list_depth >= 9:
                self.error(block.location, "Word 列表最多支持九层")
        elif isinstance(block, CaptionedBlock):
            self.target(block, bool(block.caption))
            if isinstance(block, Table) and caption_settings(block, self.profile).above:
                self.inlines(block.caption)
                self.table(block)
            else:
                if isinstance(block, Table):
                    self.table(block)
                self.inlines(block.caption)
            if isinstance(block, Figure):
                self.requests.append(block)
        elif isinstance(block, Equation):
            self.target(block, block.number)
            self.requests.append((block.latex, block.location))
        elif isinstance(block, Bibliography):
            for entry in block.entries:
                self.target(entry, True)

    def inlines(self, content: tuple[Inline, ...], *, review_literals: bool = True) -> None:
        for span in content:
            if span.kind == "ref":
                self.semantics.references.append(span)
            elif span.kind == "math":
                self.requests.append((span.text, span.location))
            elif span.kind == "link":
                self.semantics.links.append(span)
            elif span.kind == "text" and review_literals:
                citations = dict.fromkeys(_LITERAL_CITATION.findall(span.text))
                if citations:
                    self.warning(
                        span.location,
                        f"疑似手写数字引用：{'、'.join(citations)}",
                        "LITERAL_CITATION",
                        "若这些是文献引用，请改用 [@ref:键]。",
                    )
            if span.children:
                self.inlines(span.children, review_literals=review_literals and span.kind != "link")

    def table(self, block: Table) -> None:
        if len(block.alignments) > MAX_TABLE_CELLS:
            self.error(
                block.location,
                f"表格有 {len(block.alignments)} 列，Word 每行最多支持 {MAX_TABLE_CELLS} 个单元格",
                "TABLE_TOO_WIDE",
                "按列拆成多张表，每张表保留必要的标识列。",
            )
        widths = block.widths_cm
        if widths is not None:
            location = block.attributes_location or block.location
            if len(widths) != len(block.alignments) or any(not 0 < width < float("inf") for width in widths):
                self.error(location, "表格列宽须为正数且数量须等于表格列数")
            elif sum(widths) > self.profile.page.body_width + 1e-8:
                self.error(location, "表格列宽总和不能超出版心")
            elif any(Cm(width).twips < 1 for width in widths):
                self.error(location, "列宽换算后须至少为 1 twip", "TABLE_WIDTH_TOO_SMALL")
        for row in block.rows:
            for cell in row:
                self.inlines(cell)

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
        self.semantics.heading_anchors[block.location] = key

    def link(self, span: Inline, complete: bool) -> None:
        href = span.text
        if not href:
            self.error(span.location, "链接缺少目标", "LINK_INVALID")
            return
        if URI_SCHEME.match(href) or href.startswith("//"):
            self.semantics.link_targets[span] = LinkTarget(href)
            return
        try:
            parts = urlsplit(href)
            path = (span.location.path.parent / unquote(parts.path)).resolve() if parts.path else span.location.path
            if href.startswith("#") or (parts.fragment and not parts.query and path in self.anchors):
                fragment = unquote(parts.fragment)
                anchor = self.anchors[path].get(fragment)
                if anchor is None and complete:
                    hint = "同章用 #标题标识，跨章用相对路径，如 [链接文字](第二章.md#标题标识)"
                    matches = [chapter for chapter, anchors in self.anchors.items() if fragment in anchors]
                    if len(matches) == 1:
                        try:
                            relative = matches[0].relative_to(span.location.path.parent, walk_up=True)
                        except ValueError:  # A chapter on another Windows drive has no relative path.
                            pass
                        else:
                            hint = f"跨章链接可写为 [链接文字](<{relative.as_posix()}#{fragment}>)"
                    display = "".join(c if c.isprintable() else repr(c)[1:-1] for c in unquote(href))
                    self.error(span.location, f"找不到链接标题：{display}", "HEADING_NOT_FOUND", hint)
                elif anchor is not None:
                    self.semantics.link_targets[span] = LinkTarget(anchor, internal=True)
                return
            url = path.absolute().as_uri()
        except (OSError, RuntimeError, ValueError):
            self.error(span.location, f"无效的相对链接：{href}", "LINK_INVALID")
            return
        suffix = (f"?{parts.query}" if parts.query else "") + (f"#{parts.fragment}" if parts.fragment else "")
        self.semantics.link_targets[span] = LinkTarget(url + suffix)
