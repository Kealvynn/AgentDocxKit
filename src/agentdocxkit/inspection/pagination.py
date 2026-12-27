"""Evaluate measured pagination without starting a desktop process."""

import re
from pathlib import Path

from agentdocxkit.domain.conventions import SOURCE_PATTERN
from agentdocxkit.domain.model import Figure, Heading, Table
from agentdocxkit.domain.numbered import NUMBERED_BLOCKS
from agentdocxkit.domain.project import LayoutChecks
from agentdocxkit.ooxml.style_names import REFERENCES_HEADING
from agentdocxkit.preparation.document import ReadyDocument
from agentdocxkit.results import AuditEvidence
from agentdocxkit.word.protocol import LayoutResult, WordIssue, WordLayout


def evaluate_layout(layout: LayoutResult, ready: ReadyDocument | None, evidence: AuditEvidence) -> LayoutResult:
    checks = ready.layout_checks if ready else LayoutChecks()
    if layout["status"] == "passed" or layout["status"] == "failed":
        issues = [item.copy() for item in layout["issues"]]
        if checks.min_pages or checks.max_pages:
            pages = layout["pages"]
            if pages < checks.min_pages or (checks.max_pages and pages > checks.max_pages):
                issues.append(
                    {
                        "code": "WORD_TOTAL_PAGES",
                        "severity": "error",
                        "actual": pages,
                        "min": checks.min_pages,
                        "max": checks.max_pages,
                    }
                )
        if ready and ready.resources.cover_docx:
            starts = layout["section_start_pages"]
            if len(starts) != len(evidence["sections"]) or starts[:2] != [1, 2]:
                issue: WordIssue = {"code": "WORD_COVER_PAGES", "path": str(ready.resources.cover_docx.path)}
                if len(starts) != len(evidence["sections"]):
                    issue["expected"], issue["actual"] = len(evidence["sections"]), len(starts)
                elif len(starts) >= 2:
                    issue["expected"], issue["actual"], issue["page"] = 1, starts[1] - 1, starts[1]
                issues.append(issue)
        if ready is not None:
            issues.extend(_verify_heading_numbers(layout, ready))
        if ready is not None and ready.profile.contents.enabled:
            issues.extend(_verify_toc(layout, ready))
        if checks.table_splits and ready:
            expected = sum(
                isinstance(block, Table) for chapter in ready.manuscript.body_chapters for block in chapter.blocks
            )
            if layout["tables_checked"] != expected:
                issues.append({"code": "WORD_TABLE_COUNT", "expected": expected, "actual": layout["tables_checked"]})
        if checks.captions_same_page:
            expected = sum(
                evidence["sequences"].get(NUMBERED_BLOCKS[kind].sequence or "", 0) for kind in (Figure, Table)
            )
            checked = layout["captions_checked"]
            if checked < expected:
                issues.append({"code": "WORD_CAPTION_SOURCE_MISSING", "expected": expected, "actual": checked})
        if ready is not None:
            _locate_word_issues(issues, ready.manuscript.sources)
        result = layout.copy()
        result["issues"] = issues
        if any(issue.get("severity") != "warning" for issue in issues):
            result["status"] = "failed"
        return result
    return layout


def _verify_heading_numbers(layout: WordLayout, ready: ReadyDocument) -> list[WordIssue]:
    issues: list[WordIssue] = []
    expected = [
        block for chapter in ready.manuscript.body_chapters for block in chapter.blocks if isinstance(block, Heading)
    ]
    actual = [h for h in layout["headings"] if h["style"] != REFERENCES_HEADING]
    if len(expected) != len(actual):
        issues.append({"code": "WORD_HEADING_COUNT", "expected": len(expected), "actual": len(actual)})
        return issues
    for block, entry in zip(expected, actual, strict=True):
        numbered = ready.profile.headings.numbering != "none" and block.number
        if numbered != bool((entry["number"] or "").strip()):
            issues.append(
                {
                    "code": "WORD_HEADING_NUMBER",
                    "heading": entry["title"],
                    "page": entry["page"],
                    "display_page": entry["display_page"],
                    "source": entry.get("source"),
                    "expected": int(numbered),
                    "actual": int(not numbered),
                }
            )
    return issues


def _verify_toc(layout: WordLayout, ready: ReadyDocument) -> list[WordIssue]:
    issues: list[WordIssue] = []
    contents = ready.profile.contents
    wanted = [
        heading
        for heading in (*layout["front_headings"], *layout["headings"])
        if (
            (heading["toc"] and contents.first_level <= heading["level"] <= contents.last_level)
            or (heading["style"] == REFERENCES_HEADING and ready.profile.references.toc_level)
        )
    ]
    actual = layout["toc_entries"]
    if len(actual) != len(wanted):
        issues.append({"code": "WORD_TOC_COUNT", "expected": len(wanted), "actual": len(actual)})
    for entry, heading in zip(actual, wanted, strict=False):
        title = "".join(((heading["number"] or "") + heading["title"]).split())
        if "".join(entry["text"].split()) != title or entry["display_page"] != heading["display_page"]:
            issues.append(
                {
                    "code": "WORD_TOC_ENTRY",
                    "heading": heading["title"],
                    "page": heading["page"],
                    "display_page": heading["display_page"],
                    "source": heading.get("source"),
                    "expected": heading["display_page"],
                    "actual": entry["display_page"],
                }
            )
    return issues


def _locate_word_issues(issues: list[WordIssue], sources: tuple[Path, ...]) -> None:
    for issue in issues:
        anchor = issue.pop("source", None)
        match = re.fullmatch(SOURCE_PATTERN, anchor or "")
        if match and int(match[1]) < len(sources):
            issue["path"] = str(sources[int(match[1])])
            issue["line"] = int(match[2])
