"""Resolve references and load the resources needed by the Word renderer."""

from collections import Counter
from dataclasses import dataclass, field
from io import BytesIO
from pathlib import Path
import re
from struct import error as StructError
from urllib.parse import unquote, urlsplit
import warnings

from docx.image.exceptions import InvalidImageStreamError, UnexpectedEndOfFileError, UnrecognizedImageError
from docx.image.image import Image
from lxml.etree import _Element
from PIL import Image as RasterImage

from .diagnostics import Diagnostic, Location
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
    Quote,
    Table,
)
from .numbered import NUMBERED_BLOCKS, NumberedKind
from .profiles import Profile
from .project import Cover, LayoutChecks


_URI_SCHEME = re.compile(r"^[a-z][a-z0-9+.-]*:", re.IGNORECASE)
_WINDOWS_DRIVE = re.compile(r"^[a-z]:[/\\]", re.IGNORECASE)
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
    numbers: dict[Location, Target]
    targets: dict[str, Target]
    images: dict[Location, bytes]
    math: dict[str, _Element]
    heading_anchors: dict[Location, str]
    link_targets: dict[Inline, LinkTarget]
    references: list[Inline] = field(default_factory=list)
    cover: Cover | None = None
    layout_checks: LayoutChecks = LayoutChecks()


def validate(manuscript: Manuscript, profile: Profile) -> tuple[ReadyDocument, list[Diagnostic]]:
    return _Validator(manuscript, profile).run()


def _inline_text(content: tuple[Inline, ...]) -> str:
    return "".join(_inline_text(span.children) if span.children else span.text for span in content)


class _Validator:
    def __init__(self, manuscript: Manuscript, profile: Profile):
        self.ready = ReadyDocument(manuscript, profile, {}, {}, {}, {}, {}, {})
        self.diagnostics: list[Diagnostic] = []
        self.counts: Counter[str] = Counter()
        self.seen_keys: dict[str, Location] = {}
        self.source_numbers = {path: index for index, path in enumerate(manuscript.sources, 1)}
        self.anchors: dict[Path, dict[str, str]] = {path: {} for path in manuscript.sources}
        self.pending_links: list[Inline] = []

    def run(self) -> tuple[ReadyDocument, list[Diagnostic]]:
        blocks = self.ready.manuscript.blocks
        previous_heading = 0
        for index, block in enumerate(blocks):
            front = block.location.path in self.ready.manuscript.front_sources
            if isinstance(block, Bibliography) and (front or index != len(blocks) - 1):
                self.error(block.location, "全文只允许在末尾放置一个参考文献块")
            if isinstance(block, Heading):
                if block.level > len(self.ready.profile.headings.levels):
                    self.error(block.location, f"所选版式只定义了 {len(self.ready.profile.headings.levels)} 级标题")
                elif not front and block.number and self.ready.profile.headings.numbering != "none":
                    if block.level > previous_heading + 1:
                        self.error(block.location, "启用标题编号时须从一级标题开始并逐级展开")
                    previous_heading = block.level
                self.heading_anchor(block)
            self.block(block)
        for span in self.ready.references:
            if span.text not in self.ready.targets:
                self.error(span.location, f"找不到交叉引用目标：{span.text}", "REFERENCE_NOT_FOUND",
                           "检查标识拼写及对应的图、表、公式、代码或文献。")
        for span in self.pending_links:
            self.link(span)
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
            settings = getattr(self.ready.profile, kind.profile_section)
            target = Target(kind, self.counts[kind.prefix], block.key, settings.number_pattern)
            self.ready.numbers[block.location] = target
            if block.key:
                self.ready.targets.setdefault(block.key, target)

    def block(self, block: Block, list_depth: int = 0) -> None:
        if isinstance(block, Paragraph):
            self.inlines(block.content)
        elif isinstance(block, Quote):
            for child in block.blocks:
                self.block(child, list_depth)
        elif isinstance(block, ListBlock):
            if list_depth >= 9:
                self.error(block.location, "Word 列表最多支持九层")
            for item in block.items:
                for child in item:
                    self.block(child, list_depth + 1)
        elif isinstance(block, Figure):
            self.target(block, bool(block.caption))
            self.inlines(block.caption)
            self.figure(block)
        elif isinstance(block, Table):
            self.target(block, bool(block.caption))
            caption_above = self.ready.profile.table_caption.position == "above"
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
                self.pending_links.append(span)
            elif span.kind == "text" and review_literals:
                citations = dict.fromkeys(_LITERAL_CITATION.findall(span.text))
                if citations:
                    self.warning(span.location, f"疑似手写数字引用：{'、'.join(citations)}", "LITERAL_CITATION",
                                 "若这些是文献引用，请改用 [@ref:键]。")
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
        if not block.path:
            self.warning(block.location, "稿件仍有未提供文件的图片占位", "FIGURE_PLACEHOLDER",
                         "正式交付时提供对应的本地图片文件。")
            return
        if _URI_SCHEME.match(block.path) and not _WINDOWS_DRIVE.match(block.path):
            self.error(block.location, "图片须使用本地文件路径")
            return
        path = block.location.path.parent / unquote(block.path)
        try:
            data = path.read_bytes()
        except (OSError, ValueError) as error:
            self.error(block.location, f"无法读取图片 {path}：{error}", "IMAGE_READ_FAILED",
                       "检查相对于当前章节文件的图片路径。")
            return
        try:
            image = Image.from_blob(data)
            if min(image.px_width, image.px_height, image.horz_dpi, image.vert_dpi) <= 0:
                raise InvalidImageStreamError
            with warnings.catch_warnings():
                warnings.simplefilter("error", RasterImage.DecompressionBombWarning)
                with RasterImage.open(BytesIO(data)) as raster:
                    raster.load()
        except (InvalidImageStreamError, UnexpectedEndOfFileError, UnrecognizedImageError,
                RasterImage.DecompressionBombError, RasterImage.DecompressionBombWarning,
                StructError, UnicodeError, IndexError, OSError, ValueError):
            self.error(block.location, f"图片损坏或格式不受支持：{path}", "IMAGE_INVALID")
        else:
            self.ready.images[block.location] = data

    def table(self, block: Table) -> None:
        widths = block.widths_cm
        if widths is not None:
            location = block.attributes_location or block.location
            if len(widths) != len(block.alignments) or any(not 0 < width < float("inf") for width in widths):
                self.error(location, "表格列宽须为正数且数量须等于表格列数")
            elif sum(widths) > self.ready.profile.page.body_width + 1e-8:
                self.error(location, "表格列宽总和不能超出版心")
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

    def link(self, span: Inline) -> None:
        href = span.text
        if not href or _URI_SCHEME.match(href) or href.startswith("//"):
            self.ready.link_targets[span] = LinkTarget(href)
            return
        try:
            parts = urlsplit(href)
            path = (span.location.path.parent / unquote(parts.path)).resolve() if parts.path else span.location.path
            if href.startswith("#") or (parts.fragment and not parts.query and path in self.anchors):
                anchor = self.anchors[path].get(unquote(parts.fragment))
                if anchor is None:
                    self.error(span.location, f"找不到链接标题：{href}", "HEADING_NOT_FOUND")
                else:
                    self.ready.link_targets[span] = LinkTarget(anchor, internal=True)
                return
            url = path.absolute().as_uri()
        except (OSError, RuntimeError, ValueError):
            self.error(span.location, f"无效的相对链接：{href}", "LINK_INVALID")
            return
        suffix = (f"?{parts.query}" if parts.query else "") + (f"#{parts.fragment}" if parts.fragment else "")
        self.ready.link_targets[span] = LinkTarget(url + suffix)
