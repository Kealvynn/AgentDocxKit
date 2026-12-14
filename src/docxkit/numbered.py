"""Definitions shared by the source parser and Word numbering."""

from dataclasses import dataclass

from .model import CodeBlock, Equation, Figure, Reference, Table


@dataclass(frozen=True)
class NumberedKind:
    prefix: str
    profile_section: str
    sequence: str
    caption_style: str | None = None

    def settings(self, profile):
        return getattr(profile, self.profile_section)


NUMBERED_BLOCKS = {
    Figure: NumberedKind("fig", "figure_caption", "Figure", "ADK Figure Caption"),
    Table: NumberedKind("tab", "table_caption", "Table", "ADK Table Caption"),
    CodeBlock: NumberedKind("code", "code_caption", "Listing", "ADK Code Caption"),
    Equation: NumberedKind("eq", "equations", "Equation"),
    Reference: NumberedKind("ref", "references", "Reference"),
}
