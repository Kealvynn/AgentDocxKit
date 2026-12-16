"""Resolve references and load the resources needed by the Word renderer."""

import re
from collections import Counter
from dataclasses import dataclass, field, replace
from pathlib import Path
from urllib.parse import unquote, urlsplit

from docx.shared import Cm
from lxml.etree import _Element

from .diagnostics import Diagnostic, Location
from .images import ImageCache, PreparedImage
from .inputs import URI_SCHEME
from .math import MathError, latex_to_omml
from .model import (
    Bibliography,
    Block,
    CodeBlock,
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
from .numbered import NUMBERED_BLOCKS, NumberedKind
from .profiles import Profile
from .project import Cover, LayoutChecks, Project

_SPACE_OR_PUNCTUATION = re.compile(r"[^\w\s-]", re.UNICODE)
_LITERAL_CITATION = re.compile(r"\[\d{1,4}(?:\s*[,，、–-]\s*\d{1,4})*\]")


@dataclass(frozen=True)
class Target:
    kind: NumberedKind
    number: int
    key: str | None
    pattern: str

    @property
    def display(self) -> str:
        return self.pattern.replace("{n}", str(self.number))


@dataclass(frozen=True)
class LinkTarget:
    value: str
    internal: bool = False


@dataclass(frozen=True)
class ReadyDocument:
    manuscript: Manuscript
    profile: Profile
    numbers: dict[Location, Target] = field(default_factory=dict)
    targets: dict[str, Target] = field(default_factory=dict)
    images: dict[Location, PreparedImage] = field(default_factory=dict)
    math: dict[str, _Element] = field(default_factory=dict)
    heading_anchors: dict[Location, str] = field(default_factory=dict)
    # Equal links share a destination. Rendering still visits each inline occurrence.
    links: list[Inline] = field(default_factory=list)
    link_targets: dict[Inline, LinkTarget] = field(default_factory=dict)
    references: list[Inline] = field(default_factory=list)
    cover: Cover | None = None
    layout_checks: LayoutChecks = LayoutChecks()
    cover_logo: PreparedImage | None = None
    profile_fingerprint: str = ""

    @property
    def title(self) -> str:
        return self.cover.title if self.cover else self.manuscript.title or ""


def validate(
    manuscript: Manuscript, profile: Profile, *, project: Project | None = None, complete: bool = True
) -> tuple[ReadyDocument, list[Diagnostic]]:
    return _Validator(manuscript, profile).run(project, complete)


def _inline_text(content: tuple[Inline, ...]) -> str:
    return "".join(_inline_text(span.children) if span.children else span.text for span in content)


class _Validator:
    def __init__(self, manuscript: Manuscript, profile: Profile):
        self.ready = ReadyDocument(manuscript, profile)
        self.diagnostics: list[Diagnostic] = []
        self.counts: Counter[str] = Counter()
        self.seen_keys: dict[str, Location] = {}
        self.source_numbers = {path: index for index, path in enumerate(manuscript.sources, 1)}
        self.anchors: dict[Path, dict[str, str]] = {path: {} for path in manuscript.sources}
        self.images = ImageCache()

    def run(self, project: Project | None, complete: bool) -> tuple[ReadyDocument, list[Diagnostic]]:
        source = self.ready.manuscript
        if project is not None:
            cover = project.cover
            logo = (
                self.image(Location(project.entry), cover.logo, self.ready.profile.cover.logo_width_cm)
                if cover and cover.logo
                else None
            )
            self.ready = replace(self.ready, cover=cover, cover_logo=logo, layout_checks=project.layout_checks)
        if len(self.ready.title) > 255:
            origin = source.sources[0] if not self.ready.cover and source.title and source.sources else source.path
            self.error(
                Location(origin, None if self.ready.cover else 1), "Word 文档属性标题最多 255 个字符", "TITLE_TOO_LONG"
            )
        blocks = source.blocks
        front = {chapter.path for chapter in source.front_chapters}
        previous_heading = 0
        for index, block in enumerate(blocks):
            in_front = block.location.path in front
            if isinstance(block, Bibliography) and (in_front or (complete and index != len(blocks) - 1)):
                self.error(block.location, "全文只允许在末尾放置一个参考文献块")
            if isinstance(block, Heading):
                if block.level > len(self.ready.profile.headings.levels):
                    self.error(block.location, f"所选版式只定义了 {len(self.ready.profile.headings.levels)} 级标题")
                elif complete and not in_front and block.number and self.ready.profile.headings.numbering != "none":
                    if block.level > previous_heading + 1:
                        self.error(block.location, "启用标题编号时须从一级标题开始并逐级展开")
                    previous_heading = block.level
                self.heading_anchor(block)
            for child, depth in walk_blocks((block,)):
                self.block(child, depth)
        for span in self.ready.references:
            if complete and span.text not in self.ready.targets:
                self.error(
                    span.location,
                    f"找不到交叉引用目标：{span.text}",
                    "REFERENCE_NOT_FOUND",
                    "检查标识拼写及对应的图、表、公式、代码或文献。",
                )
        for span in self.ready.links:
            self.link(span, complete)
        return self.ready, self.diagnostics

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
            settings = kind.settings(self.ready.profile)
            target = Target(kind, self.counts[kind.prefix], block.key, settings.number_pattern)
            self.ready.numbers[block.location] = target
            if block.key:
                self.ready.targets.setdefault(block.key, target)

    def block(self, block: Block, list_depth: int = 0) -> None:
        if isinstance(block, Paragraph):
            self.inlines(block.content)
        elif isinstance(block, ListBlock):
            if list_depth >= 9:
                self.error(block.location, "Word 列表最多支持九层")
        elif isinstance(block, Figure):
            self.target(block, bool(block.caption))
            self.inlines(block.caption)
            self.figure(block)
        elif isinstance(block, Table):
            self.target(block, bool(block.caption))
            caption_above = self.ready.profile.table_caption.above
            if caption_above:
                self.inlines(block.caption)
            self.table(block)
            if not caption_above:
                self.inlines(block.caption)
        elif isinstance(block, CodeBlock):
            self.target(block, bool(block.caption))
            self.inlines(block.caption)
        elif isinstance(block, Equation):
            self.target(block, block.number)
            self.formula(block.latex, block.location)
        elif isinstance(block, Bibliography):
            for entry in block.entries:
                self.target(entry, True)

    def inlines(self, content: tuple[Inline, ...], *, review_literals: bool = True) -> None:
        for span in content:
            if span.kind == "ref":
                self.ready.references.append(span)
            elif span.kind == "math":
                self.formula(span.text, span.location)
            elif span.kind == "link":
                self.ready.links.append(span)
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

    def formula(self, latex: str, location: Location) -> None:
        if latex in self.ready.math:
            return
        try:
            self.ready.math[latex] = latex_to_omml(latex)
        except MathError as error:
            self.error(location, str(error), "MATH_INVALID")
        except RecursionError:
            self.error(location, "公式嵌套层级过深", "MATH_INVALID")

    def figure(self, block: Figure) -> None:
        width = block.width_cm
        if width is not None and not 0 < width <= self.ready.profile.page.body_width + 1e-8:
            self.error(block.attributes_location or block.location, "图片宽度必须为正数且不能超出版心")
            return
        if not block.path:
            self.warning(
                block.location,
                "稿件仍有未提供文件的图片占位",
                "FIGURE_PLACEHOLDER",
                "正式交付时提供对应的本地图片文件。",
            )
            return
        data = self.image(
            block.location,
            unquote(block.path),
            width if width is not None else self.ready.profile.figures.width_cm,
            block.attributes_location,
        )
        if data is not None:
            self.ready.images[block.location] = data

    def image(
        self, location: Location, name: str, width: float, size_location: Location | None = None
    ) -> PreparedImage | None:
        data, issue = self.images.load(location, name, min(width, self.ready.profile.page.body_width), size_location)
        if issue is not None:
            self.diagnostics.append(issue)
        return data

    def table(self, block: Table) -> None:
        widths = block.widths_cm
        if widths is not None:
            location = block.attributes_location or block.location
            if len(widths) != len(block.alignments) or any(not 0 < width < float("inf") for width in widths):
                self.error(location, "表格列宽须为正数且数量须等于表格列数")
            elif sum(widths) > self.ready.profile.page.body_width + 1e-8:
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
        self.ready.heading_anchors[block.location] = key

    def link(self, span: Inline, complete: bool) -> None:
        href = span.text
        if not href:
            self.error(span.location, "链接缺少目标", "LINK_INVALID")
            return
        if URI_SCHEME.match(href) or href.startswith("//"):
            self.ready.link_targets[span] = LinkTarget(href)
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
                    self.ready.link_targets[span] = LinkTarget(anchor, internal=True)
                return
            url = path.absolute().as_uri()
        except (OSError, RuntimeError, ValueError):
            self.error(span.location, f"无效的相对链接：{href}", "LINK_INVALID")
            return
        suffix = (f"?{parts.query}" if parts.query else "") + (f"#{parts.fragment}" if parts.fragment else "")
        self.ready.link_targets[span] = LinkTarget(url + suffix)
