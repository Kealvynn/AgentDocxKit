"""Operation outcomes shared by the CLI and Python callers."""

from __future__ import annotations

from dataclasses import dataclass
from pathlib import Path
from typing import TYPE_CHECKING, Literal, NotRequired, TypedDict

from agentdocxkit.diagnostics import Diagnostic, Location

if TYPE_CHECKING:
    from agentdocxkit.word.protocol import LayoutResult, RefreshResult


@dataclass(frozen=True)
class Result:
    input: Path
    sources: tuple[Path, ...] = ()
    profile: Path | None = None
    profile_fingerprint: str | None = None
    effective_profile: dict | None = None
    output: Path | None = None
    diagnostics: tuple[Diagnostic, ...] = ()
    status: int = 0


class ProfileEvidence(TypedDict):
    path: str | None
    fingerprint: str
    build_fingerprint: str | None


class ObjectCounts(TypedDict):
    images: int
    tables: int
    equations: int
    code_blocks: int


class AuditEvidence(TypedDict):
    sections: list[dict[str, float]]
    styles: dict[str, dict[str, str | float | bool | None]]
    fields: dict[str, int]
    sequences: dict[str, int]
    bookmark_count: int
    objects: ObjectCounts
    source_checked: bool
    structure_status: Literal["passed", "failed"]
    source_comparison: NotRequired[dict[str, int | str]]
    profile: NotRequired[ProfileEvidence]
    layout_checks: dict[str, object]
    word_layout: NotRequired[LayoutResult]


@dataclass(frozen=True)
class AuditResult:
    input: Path
    evidence: AuditEvidence | None
    diagnostics: tuple[Diagnostic, ...]
    status: int


@dataclass(frozen=True)
class RefreshOutcome:
    input: Path
    refresh: RefreshResult
    diagnostics: tuple[Diagnostic, ...] = ()

    @property
    def status(self) -> int:
        return 0 if self.refresh["status"] == "passed" else 1


Outcome = Result | AuditResult | RefreshOutcome


def internal_failure(command: str, path: Path, error: Exception) -> Outcome:
    message = f"{type(error).__name__}: {error}"
    issues = (Diagnostic(Location(path), message, "INTERNAL_ERROR"),)
    if command == "audit":
        return AuditResult(path, None, issues, 1)
    if command == "refresh":
        return RefreshOutcome(path, {"status": "error", "reason": message}, issues)
    return Result(path, diagnostics=issues, status=1)
