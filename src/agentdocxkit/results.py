"""Command outcomes and their stable JSON representation. No console I/O."""

from __future__ import annotations

from dataclasses import dataclass
from pathlib import Path
from typing import TYPE_CHECKING, Literal, NotRequired, TypedDict

from . import __version__
from .diagnostics import Diagnostic, Location

if TYPE_CHECKING:
    from .word_layout import LayoutResult, RefreshResult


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


def _diagnostics(issues: tuple[Diagnostic, ...]) -> list[dict]:
    return [
        {
            "code": issue.code,
            "severity": issue.severity,
            "path": str(issue.location.path),
            "line": issue.location.line,
            "message": issue.message,
            "hint": issue.hint,
        }
        for issue in issues
    ]


def json_result(result: Outcome, *, show_profile: bool = False) -> dict[str, object]:
    data: dict[str, object] = {
        "schema_version": 2 if isinstance(result, RefreshOutcome) else 1,
        "tool_version": __version__,
        "status": "error" if result.status else "ok",
        "input": str(result.input),
    }
    if not isinstance(result, RefreshOutcome) or result.diagnostics:
        data["diagnostics"] = _diagnostics(result.diagnostics)
    if isinstance(result, RefreshOutcome):
        data["output"] = result.refresh.get("output")
        data["word_refresh"] = {key: value for key, value in result.refresh.items() if key != "output"}
    elif isinstance(result, AuditResult):
        data["evidence"] = result.evidence
    else:
        profile: dict[str, object] | None = None
        if result.profile_fingerprint is not None or result.profile is not None:
            profile = {
                "path": str(result.profile) if result.profile is not None else None,
                "fingerprint": result.profile_fingerprint,
            }
            if show_profile:
                profile["effective"] = result.effective_profile
        data["sources"] = [str(path) for path in result.sources]
        data["profile"] = profile
        data["output"] = str(result.output) if result.output is not None else None
    return data
