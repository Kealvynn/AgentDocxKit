from dataclasses import dataclass
from pathlib import Path

from .diagnostics import Location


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
    level: int
    number: bool = True
    toc: bool | None = None
    page_break_before: bool | None = None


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
NumberedBlock = Figure | Table | Equation | CodeBlock | Reference


@dataclass(frozen=True)
class Manuscript:
    path: Path
    title: str
    subtitle: str
    blocks: tuple[Block, ...]
    sources: tuple[Path, ...]
    front_sources: tuple[Path, ...] = ()
