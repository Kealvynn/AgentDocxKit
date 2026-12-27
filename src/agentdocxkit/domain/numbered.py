"""Definitions shared by the source parser and Word numbering."""

from collections.abc import Callable
from dataclasses import dataclass

from agentdocxkit.domain.layout import Caption, Equations, Profile, References
from agentdocxkit.domain.model import CaptionedBlock, CodeBlock, Equation, Figure, NumberedBlock, Reference, Table


@dataclass(frozen=True)
class NumberedKind:
    prefix: str
    settings: Callable[[Profile], Caption | Equations | References]
    sequence: str | None
    caption_style: str | None = None


NUMBERED_BLOCKS: dict[type[NumberedBlock], NumberedKind] = {
    Figure: NumberedKind("fig", lambda p: p.figure_caption, "图", "ADK Figure Caption"),
    Table: NumberedKind("tab", lambda p: p.table_caption, "表", "ADK Table Caption"),
    CodeBlock: NumberedKind("code", lambda p: p.code_caption, "代码", "ADK Code Caption"),
    Equation: NumberedKind("eq", lambda p: p.equations, "公式"),
    Reference: NumberedKind("ref", lambda p: p.references, None),
}


def caption_settings(block: CaptionedBlock, profile: Profile) -> Caption:
    settings = NUMBERED_BLOCKS[type(block)].settings(profile)
    assert isinstance(settings, Caption)
    return settings
