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
from agentdocxkit.domain.conventions import PROFILE_PREFIX
from agentdocxkit.domain.project import LayoutChecks
from agentdocxkit.inspection.document import inspect_document
from agentdocxkit.inspection.pagination import evaluate_layout
from agentdocxkit.preparation.document import prepare
from agentdocxkit.results import AuditEvidence, AuditResult
from agentdocxkit.word.desktop import WORD_TIMEOUT, inspect_layout


def validate_audit_options(source: Path | None, profile: Path | None) -> None:
    if profile is not None and source is None:
        raise ValueError("audit --profile 须与 --source 一起使用")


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
        issue = Diagnostic(location, f"无法读取 DOCX：{error}", "DOCX_READ_FAILED")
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
            raise InvalidXmlError("缺少 w:body 正文节点")
        # python-docx also parses properties lazily during inspection.
        evidence, diagnostics = inspect_document(document, location, ready)
    except (InvalidXmlError, LxmlError, ValueError) as error:
        return read_failure(error)
    if ready is not None:
        identifier = document.core_properties.identifier or ""
        built = identifier.removeprefix(PROFILE_PREFIX) if identifier.startswith(PROFILE_PREFIX) else None
        evidence["profile"] = {
            "path": str(prepared.profile) if prepared.profile else None,
            "fingerprint": ready.profile_fingerprint,
            "build_fingerprint": built,
        }
        if built is None and require_word:
            diagnostics.append(Diagnostic(location, "正式验收缺少构建版式指纹，请从源稿重建", "DOCX_PROFILE_MISSING"))
        if built is not None and built != ready.profile_fingerprint:
            diagnostics.append(
                Diagnostic(
                    location,
                    "审计版式或外部封面与构建时不同",
                    "DOCX_PROFILE_MISMATCH",
                    "请核对清单或传入构建时的 --profile，版式或封面修改后须重建",
                )
            )
    evidence["structure_status"] = "failed" if diagnostics else "passed"
    if require_word:
        source_diagnostics = tuple(
            replace(d, severity="error") if d.code == "FIGURE_PLACEHOLDER" else d for d in source_diagnostics
        )
    if word or require_word:
        front = (
            evidence["fields"].get("TOC")
            or any(name.startswith(("ADK Cover ", "ADK Front ")) for name in evidence["styles"])
            or (ready and (ready.manuscript.front_count or ready.resources.cover_docx))
        )
        checks = ready.layout_checks if ready else LayoutChecks()
        layout = inspect_layout(
            path,
            checks,
            front_matter=bool(front),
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
