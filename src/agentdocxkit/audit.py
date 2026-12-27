"""Read layout and reference evidence directly from an AgentDocxKit DOCX."""

import zlib
from dataclasses import replace
from pathlib import Path
from zipfile import BadZipFile

from docx import Document
from docx.exceptions import InvalidXmlError
from docx.opc.exceptions import PackageNotFoundError
from lxml.etree import LxmlError

from agentdocxkit.diagnostics import Diagnostic, Location
from agentdocxkit.domain.project import LayoutChecks
from agentdocxkit.inspection.document import inspect_document
from agentdocxkit.inspection.pagination import evaluate_layout
from agentdocxkit.preparation.document import prepare
from agentdocxkit.results import AuditEvidence, AuditResult
from agentdocxkit.word.desktop import WORD_TIMEOUT, inspect_layout


def validate_audit_options(source: Path | None, profile: Path | None) -> None:
    if profile is not None and source is None:
        raise ValueError("audit --profile requires --source")


def audit_document(
    path: Path,
    *,
    source: Path | None = None,
    profile: Path | None = None,
    word: bool = False,
    require_word: bool = False,
    word_timeout: float = WORD_TIMEOUT,
) -> AuditResult:
    validate_audit_options(source, profile)
    location = Location(path.absolute())
    ready = None
    source_diagnostics: tuple[Diagnostic, ...] = ()
    if source is not None:
        prepared, ready = prepare(source, profile=profile)
        source_diagnostics = prepared.diagnostics
        if ready is None:
            return AuditResult(location.path, None, source_diagnostics, prepared.status)

    def read_failure(error: Exception) -> AuditResult:
        issue = Diagnostic(location, f"Cannot read DOCX: {error}", "DOCX_READ_FAILED")
        return AuditResult(location.path, None, (*source_diagnostics, issue), 1)

    try:
        document = Document(str(path))
    except (
        OSError,
        BadZipFile,
        PackageNotFoundError,
        LxmlError,
        KeyError,
        ValueError,
        RuntimeError,
        zlib.error,
        EOFError,
    ) as error:
        return read_failure(error)
    try:
        if document.element.body is None:
            raise InvalidXmlError("Missing w:body element")
        # python-docx also parses properties lazily during inspection.
        evidence, diagnostics = inspect_document(document, location, ready)
    except (InvalidXmlError, LxmlError, ValueError) as error:
        return read_failure(error)
    if require_word:
        source_diagnostics = tuple(
            replace(d, severity="error") if d.code == "FIGURE_PLACEHOLDER" else d for d in source_diagnostics
        )
    if word or require_word:
        front = (
            ready.has_front_matter
            if ready
            else (
                "TOC" in evidence["fields"]
                or any(name.startswith(("ADK Cover ", "ADK Front ")) for name in evidence["styles"])
            )
        )
        checks = ready.layout_checks if ready else LayoutChecks()
        layout = inspect_layout(
            path,
            checks,
            front_matter=front,
            page_numbers=bool(ready and ready.profile.footer.page_numbers),
            timeout=word_timeout,
        )
        layout = evaluate_layout(layout, ready, evidence)
        evidence["word_layout"] = layout
        if require_word and layout["status"] == "skipped":
            diagnostics.append(Diagnostic(location, layout["reason"], "DOCX_WORD_REQUIRED"))
    issues = (*source_diagnostics, *diagnostics)
    return AuditResult(location.path, evidence, issues, _audit_status(evidence, issues))


def _audit_status(evidence: AuditEvidence, issues: tuple[Diagnostic, ...]) -> int:
    """A known rejection takes precedence over Word execution errors."""
    layout = evidence.get("word_layout")
    if any(issue.severity == "error" for issue in issues) or (layout and layout["status"] == "failed"):
        return 2
    return 1 if layout and layout["status"] == "error" else 0
