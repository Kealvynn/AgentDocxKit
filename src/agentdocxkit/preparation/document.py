"""Prepare a manuscript once. Only successful inputs become renderable documents."""

import json
from dataclasses import asdict, dataclass, replace
from hashlib import sha256
from pathlib import Path

from agentdocxkit.diagnostics import Diagnostic, InputError, Location
from agentdocxkit.domain.layout import Profile
from agentdocxkit.domain.model import Heading, Manuscript
from agentdocxkit.domain.project import Cover, DocxCover, LayoutChecks, document_title
from agentdocxkit.domain.semantics import Semantics
from agentdocxkit.preparation.resources import PreparedResources, prepare_resources
from agentdocxkit.preparation.validation import analyze
from agentdocxkit.results import Result
from agentdocxkit.source.profiles import load_profile
from agentdocxkit.source.project import load_manuscript, load_project


@dataclass(frozen=True, kw_only=True)
class ReadyDocument:
    manuscript: Manuscript
    profile: Profile
    semantics: Semantics
    resources: PreparedResources
    cover: Cover | None
    layout_checks: LayoutChecks
    profile_fingerprint: str

    @property
    def title(self) -> str:
        return document_title(self.manuscript, self.cover)


def prepare(entry: Path, *, profile: Path | None = None) -> tuple[Result, ReadyDocument | None]:
    result = Result(entry.absolute())
    try:
        project = load_project(entry)
        profile_path = profile.resolve() if profile is not None else project.profile
        result = Result(project.entry, project.sources, profile_path)
        manuscript, parse_errors, read_status = load_manuscript(project)
        chapter_count = sum(
            isinstance(block, Heading) and block.level == 1 and block.toc is not False
            for chapter in manuscript.body_chapters
            for block in chapter.blocks
        )
        layout = load_profile(profile_path, chapter_count=chapter_count)
        effective_profile = asdict(layout)
        result = replace(result, effective_profile=effective_profile)
    except InputError as error:
        return replace(result, diagnostics=(error.diagnostic,), status=error.status), None
    except (OSError, RuntimeError, ValueError) as error:
        return replace(
            result,
            diagnostics=(Diagnostic(Location(entry), f"无法准备输入：{error}", "INPUT_PREPARATION_FAILED"),),
            status=1,
        ), None

    complete = not any(issue.severity == "error" for issue in parse_errors)
    analysis = analyze(manuscript, layout, cover=project.cover, complete=complete)
    issues = [*parse_errors, *analysis.diagnostics]
    resources = prepare_resources(analysis.requests, layout, project, issues)
    external = resources.cover_docx
    if external is not None or not isinstance(project.cover, DocxCover):
        payload = {"profile": effective_profile, "cover_sha256": external.digest} if external else effective_profile
        canonical = json.dumps(payload, sort_keys=True).encode("utf-8")
        result = replace(result, profile_fingerprint=sha256(canonical).hexdigest())
    order = {path: index for index, path in enumerate(project.sources)}
    diagnostics = sorted(
        issues,
        key=lambda error: (order.get(error.location.path, -1), error.location.line or 0),
    )
    result = replace(result, diagnostics=tuple(diagnostics))
    if any(issue.severity == "error" for issue in diagnostics):
        return replace(result, status=read_status or 2), None
    assert result.profile_fingerprint is not None
    return result, ReadyDocument(
        manuscript=manuscript,
        profile=layout,
        semantics=analysis.semantics,
        resources=resources,
        cover=project.cover,
        layout_checks=project.layout_checks,
        profile_fingerprint=result.profile_fingerprint,
    )
