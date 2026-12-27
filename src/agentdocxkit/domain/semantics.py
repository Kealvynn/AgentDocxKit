"""The resolved reference index is shared read-only by rendering and inspection."""

from collections.abc import Mapping
from dataclasses import dataclass

from agentdocxkit.diagnostics import Location
from agentdocxkit.domain.conventions import bookmark_name
from agentdocxkit.domain.model import Bibliography, Equation, Figure, Heading, Inline
from agentdocxkit.domain.numbered import NUMBERED_BLOCKS, NumberedKind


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
    numbers: Mapping[Location, Target]
    targets: Mapping[str, Target]
    heading_anchors: Mapping[Location, str]
    toc_entries: tuple[tuple[int, Heading | Bibliography], ...]
    links: tuple[Inline, ...]
    link_targets: Mapping[Inline, LinkTarget]
    references: tuple[Inline, ...]


@dataclass(frozen=True)
class Formula:
    latex: str
    location: Location


ResourceRequest = Figure | Formula
