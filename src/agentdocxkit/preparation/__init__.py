"""Read-only input to rendering and inspection, independent of the preparation workflow."""

from __future__ import annotations

from dataclasses import dataclass
from typing import TYPE_CHECKING

from agentdocxkit.domain.project import document_title

if TYPE_CHECKING:
    from pathlib import Path

    from agentdocxkit.domain.layout import Profile
    from agentdocxkit.domain.model import Manuscript
    from agentdocxkit.domain.project import Cover, LayoutChecks
    from agentdocxkit.domain.semantics import Semantics
    from agentdocxkit.preparation.resources import PreparedResources


@dataclass(frozen=True, kw_only=True)
class ReadyDocument:
    manuscript: Manuscript
    profile: Profile
    semantics: Semantics
    resources: PreparedResources
    cover: Cover | None
    layout_checks: LayoutChecks
    profile_path: Path | None
    profile_fingerprint: str

    @property
    def has_front_matter(self) -> bool:
        return (
            self.cover is not None
            or self.profile.contents.enabled
            or any(chapter.blocks for chapter in self.manuscript.front_chapters)
        )

    @property
    def title(self) -> str:
        return document_title(self.manuscript, self.cover)
