"""Report, cover and pagination requirements."""

from dataclasses import dataclass
from pathlib import Path

from agentdocxkit.domain.model import Manuscript


@dataclass(frozen=True)
class MinimalCover:
    title: str
    subtitle: str = ""
    logo: str = ""
    logo_alt: str = ""
    fields: tuple[tuple[str, str], ...] = ()


@dataclass(frozen=True)
class DocxCover:
    path: Path


Cover = MinimalCover | DocxCover


@dataclass(frozen=True)
class LayoutChecks:
    """Zero thresholds disable optional checks in the Word settings payload."""

    paragraph_min_lines: int = 0
    paragraph_max_lines: int = 0
    section_heading: str = ""
    section_max_pages: int = 0
    blank_pages: bool = True
    table_splits: bool = False
    min_pages: int = 0
    max_pages: int = 0
    heading_new_page_levels: tuple[int, ...] = ()
    captions_same_page: bool = False
    sparse_page_max_words: int = 0
    sparse_page_max_paragraphs: int = 0


@dataclass(frozen=True)
class Project:
    entry: Path
    sources: tuple[Path, ...]
    profile: Path | None = None
    cover: Cover | None = None
    layout_checks: LayoutChecks = LayoutChecks()
    front_count: int = 0


def document_title(source: Manuscript, cover: Cover | None) -> str:
    return cover.title if isinstance(cover, MinimalCover) else source.chapters[0].title
