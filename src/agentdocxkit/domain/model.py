from dataclasses import dataclass
from pathlib import Path

from agentdocxkit.diagnostics import Location


@dataclass(frozen=True)
class Inline:
    kind: str
    location: Location
    text: str = ""
    children: tuple["Inline", ...] = ()


@dataclass(frozen=True)
class Paragraph:
    location: Location
    content: tuple[Inline, ...]


@dataclass(frozen=True)
class Heading(Paragraph):
    """Shares inline validation with paragraphs. Dispatch headings first for layout and audit."""

    level: int
    number: bool = True
    toc: bool | None = None
    page_break_before: bool | None = None

    def in_toc(self, *, front: bool) -> bool:
        return not front if self.toc is None else self.toc


@dataclass(frozen=True)
class Quote:
    location: Location
    blocks: tuple["Block", ...]


@dataclass(frozen=True)
class ListBlock:
    location: Location
    ordered: bool
    start: int
    items: tuple[tuple["Block", ...], ...]


@dataclass(frozen=True)
class CodeBlock:
    location: Location
    text: str
    key: str | None = None
    caption: tuple[Inline, ...] = ()
    attributes_location: Location | None = None


@dataclass(frozen=True)
class Break:
    location: Location
    page: bool = False


@dataclass(frozen=True)
class Figure:
    location: Location
    path: str
    alt: str
    caption: tuple[Inline, ...] = ()
    key: str | None = None
    width_cm: float | None = None
    attributes_location: Location | None = None


@dataclass(frozen=True)
class Table:
    location: Location
    rows: tuple[tuple[tuple[Inline, ...], ...], ...]
    alignments: tuple[str | None, ...]
    key: str | None = None
    caption: tuple[Inline, ...] = ()
    widths_cm: tuple[float, ...] | None = None
    keep_together: bool | None = None
    merge_first_column: bool | None = None
    attributes_location: Location | None = None


@dataclass(frozen=True)
class Equation:
    location: Location
    latex: str
    key: str | None = None
    number: bool = True
    attributes_location: Location | None = None


@dataclass(frozen=True)
class Reference:
    location: Location
    key: str
    text: str


@dataclass(frozen=True)
class Bibliography:
    location: Location
    entries: tuple[Reference, ...]


Block = Paragraph | Heading | Quote | ListBlock | CodeBlock | Break | Figure | Table | Equation | Bibliography
CaptionedBlock = Figure | Table | CodeBlock
NumberedBlock = CaptionedBlock | Equation | Reference


def walk_blocks(blocks, list_depth=0, quoted=False):
    """Visit containers and their children in document order."""
    for block in blocks:
        yield block, list_depth, quoted
        if isinstance(block, Quote):
            yield from walk_blocks(block.blocks, list_depth, True)
        elif isinstance(block, ListBlock):
            for item in block.items:
                yield from walk_blocks(item, list_depth + 1, quoted)


@dataclass(frozen=True)
class Chapter:
    path: Path
    blocks: tuple[Block, ...]
    title: str = ""
    subtitle: str = ""

    @property
    def has_content(self) -> bool:
        return any(not isinstance(block, (Break, Quote, ListBlock)) for block, _, _ in walk_blocks(self.blocks))


@dataclass(frozen=True)
class Manuscript:
    path: Path
    chapters: tuple[Chapter, ...]
    front_count: int = 0

    @property
    def blocks(self) -> tuple[Block, ...]:
        return tuple(block for chapter in self.chapters for block in chapter.blocks)

    @property
    def sources(self) -> tuple[Path, ...]:
        return tuple(chapter.path for chapter in self.chapters)

    @property
    def front_chapters(self) -> tuple[Chapter, ...]:
        return self.chapters[: self.front_count]

    @property
    def body_chapters(self) -> tuple[Chapter, ...]:
        return self.chapters[self.front_count :]
