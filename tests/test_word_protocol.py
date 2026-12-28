"""Exercise the private Word protocol without requiring an Office installation."""

import json
import os
import subprocess
import unittest
from importlib.resources import files
from pathlib import Path
from tempfile import TemporaryDirectory
from unittest.mock import patch

from agentdocxkit.audit import audit_document
from agentdocxkit.pipeline import run
from agentdocxkit.word.desktop import _powershell, refresh_document
from agentdocxkit.word.protocol import parse_response

REFRESH = dict(
    protocol=3,
    operation="refresh",
    status="passed",
    pages=1,
    sequence_fields=0,
    reference_fields=0,
    toc_page_references=0,
    other_page_references=0,
    reference_updates=0,
    pagination_passes=2,
    tables_of_contents=0,
)
AUDIT = dict(
    protocol=3,
    operation="audit",
    status="passed",
    pages=1,
    section_start_pages=[1],
    body_start_page=1,
    paragraphs_checked=0,
    tables_checked=0,
    captions_checked=0,
    headings=[],
    front_headings=[],
    sections=[],
    toc_entries=[],
    issues=[],
)


class WordProtocolTests(unittest.TestCase):
    def test_issue_metadata_types_and_ranges(self):
        warning = dict(code="WORD_PARAGRAPH_LINES", severity="warning", page=1, display_page=42)
        self.assertEqual(parse_response(json.dumps(AUDIT | {"issues": [warning]}), "audit")["issues"], [warning])
        for key in (
            "page",
            "end_page",
            "object_page",
            "display_page",
            "actual",
            "expected",
            "section",
            "footer_type",
            "level",
            "words",
            "paragraphs",
            "line",
            "headings",
            "min",
            "max",
        ):
            for bad in (True, "1", -1):
                with self.subTest(key=key, bad=bad), self.assertRaises(ValueError):
                    parse_response(json.dumps(AUDIT | {"issues": [warning | {key: bad}]}), "audit")
        for change in (dict(page=2, end_page=1), dict(level=10), dict(footer_type=4), dict(section=0), dict(excerpt=1)):
            with self.subTest(change=change), self.assertRaises(ValueError):
                parse_response(json.dumps(AUDIT | {"pages": 2, "issues": [warning | change]}), "audit")

    def test_external_cover_needs_complete_section_evidence(self):
        with self.assertRaises(ValueError):
            parse_response(json.dumps({k: v for k, v in AUDIT.items() if k != "section_start_pages"}), "audit")
        from docx import Document

        with TemporaryDirectory() as folder:
            root = Path(folder)
            src, draft = root / "report.toml", root / "draft.docx"
            src.write_text('schema_version=1\nsources=["body.md"]\n[cover]\ndocx="cover.docx"', encoding="utf8")
            (root / "body.md").write_text("Body", encoding="utf8")
            cover = Document()
            cover.add_paragraph("Cover")
            cover.save(root / "cover.docx")
            self.assertEqual(run(src, output=draft).status, 0)
            for starts in ([1], [1, 1], [1, 3], [1, 2, 3], [1, 2]):
                data = AUDIT | {"pages": 3, "section_start_pages": starts}
                layout = parse_response(json.dumps(data), "audit")
                with (
                    self.subTest(starts=starts),
                    patch("agentdocxkit.audit.inspect_layout", return_value=layout),
                ):
                    result = audit_document(draft, source=src, require_word=True)
                    self.assertEqual(result.status, 0 if starts == [1, 2] else 2)
                    issues = result.evidence["word_layout"]["issues"]
                    self.assertEqual([i["code"] for i in issues], [] if starts == [1, 2] else ["WORD_COVER_PAGES"])

    def test_invalid_refresh_never_replaces_destination(self):
        with TemporaryDirectory() as directory, patch("agentdocxkit.word.desktop._powershell", return_value="ps"):
            source, target = (Path(directory) / name for name in ("a.docx", "b.docx"))
            source.write_bytes(b"new")
            target.write_bytes(b"old")
            invalid = ["", "{", "[]", "null", '{"status":"passed"}']
            invalid.extend(
                json.dumps(REFRESH | change)
                for change in (
                    {"protocol": True},
                    {"protocol": 2},
                    {"operation": "audit"},
                    {"status": "failed"},
                    {"status": "unknown"},
                    {"pages": 0},
                    {"sequence_fields": False},
                    {"reference_updates": False},
                    {"pagination_passes": 1},
                    {"toc_page_references": -1},
                    {"tables_of_contents": -1},
                    {"status": "skipped", "reason": ""},
                )
            )
            invalid.extend(json.dumps({k: v for k, v in REFRESH.items() if k != key}) for key in REFRESH)
            for raw in invalid:
                with (
                    self.subTest(raw=raw),
                    patch(
                        "agentdocxkit.word.desktop.subprocess.run",
                        return_value=subprocess.CompletedProcess([], 0, raw, ""),
                    ),
                ):
                    result = refresh_document(source, target, force=True)
                    self.assertEqual(result["status"], "error")
                    self.assertTrue(result["reason"])
                    self.assertEqual(target.read_bytes(), b"old")
                    self.assertFalse(list(target.parent.glob(".adk-refresh-*")))

    def test_publish_error_preserves_previous_output(self):
        with TemporaryDirectory() as directory:
            source, target = (Path(directory) / name for name in ("a.docx", "b.docx"))
            source.write_bytes(b"new")
            target.write_bytes(b"old")
            with (
                patch("agentdocxkit.word.desktop._run_word", return_value={"status": "passed"}),
                patch.object(Path, "replace", side_effect=PermissionError("locked")),
            ):
                result = refresh_document(source, target, force=True)
            self.assertEqual(result, {"status": "error", "reason": "locked"})
            self.assertEqual(target.read_bytes(), b"old")
            self.assertFalse(list(target.parent.glob(".adk-refresh-*")))

    def test_audit_response_contract(self):
        for key in AUDIT:
            with self.subTest(key=key), self.assertRaises(ValueError):
                parse_response(json.dumps({k: v for k, v in AUDIT.items() if k != key}), "audit")
        for change in (
            {"headings": [{}]},
            {
                "headings": [
                    dict(
                        title="A",
                        level=1,
                        style="Heading 1",
                        toc=True,
                        start=1,
                        page=1,
                        display_page=1,
                        number=None,
                        source=42,
                    )
                ]
            },
            {"issues": [None]},
            *({"status": "failed", "issues": [{"code": "X", "page": page}]} for page in (0, 2, True, "1")),
            {"issues": [{"code": "X"}]},
            {"toc_entries": [{"text": "x", "display_page": True}]},
            {"status": "failed"},
            {"sections": [1]},
            {"sections": [dict(title="A", page=1, end_page=1, pages=2)]},
            {"sections": [dict(title="A", page=1, end_page=2, pages=2)]},
            {
                "headings": [
                    dict(title="A", level=1, style="Heading 1", toc=True, start=1, page=2, display_page=1, number=None)
                ]
            },
            {"body_start_page": 2},
            *({"section_start_pages": value} for value in (None, [], [True], [1, 2], [1, "1"])),
            {"pages": 3, "section_start_pages": [1, 3, 2]},
            {"pages": 3, "section_start_pages": [2, 3]},
        ):
            with self.subTest(change=change), self.assertRaises(ValueError):
                parse_response(json.dumps(AUDIT | change), "audit")
        for status, severity in (("failed", "error"), ("passed", "warning")):
            result = parse_response(
                json.dumps(AUDIT | {"status": status, "issues": [{"severity": severity, "code": "X"}]}), "audit"
            )
            self.assertEqual(result["status"], status)
            self.assertNotIn("protocol", result)
            self.assertNotIn("operation", result)

    def test_audit_distinguishes_skip_from_bad_response(self):
        with TemporaryDirectory() as directory:
            source = Path(directory) / "a.md"
            source.write_text("body", encoding="utf8")
            draft = source.with_suffix(".docx")
            self.assertEqual(run(source, output=draft).status, 0)
            with patch("agentdocxkit.word.desktop._powershell", return_value=None):
                for strict in (False, True):
                    result = audit_document(draft, word=True, require_word=strict)
                    self.assertEqual(result.status, 2 if strict else 0)
                    self.assertEqual(result.evidence["word_layout"]["status"], "skipped")
            with (
                patch("agentdocxkit.word.desktop._powershell", return_value="ps"),
                patch(
                    "agentdocxkit.word.desktop.subprocess.run",
                    return_value=subprocess.CompletedProcess([], 0, '{"status":"passed"}', ""),
                ),
            ):
                result = audit_document(draft, word=True)
                self.assertEqual(result.status, 1)
                self.assertEqual(result.evidence["structure_status"], "passed")
                self.assertEqual(result.evidence["word_layout"]["status"], "error")

    @unittest.skipUnless(_powershell(), "Windows PowerShell")
    def test_powershell_rejects_bad_requests_before_com(self):
        script = files("agentdocxkit.word").joinpath("desktop.ps1").read_text(encoding="utf8")
        request = dict(protocol=3, operation="audit", path="invalid", deadline=1234567890123, timeout=0.1)
        for change, reason in (
            ({}, "front_matter"),
            ({"protocol": 2}, "Unsupported"),
            ({"operation": "unknown"}, "Unsupported"),
            ({"timeout": True}, "deadline"),
        ):
            with self.subTest(change=change):
                raw = subprocess.check_output(
                    [_powershell(), "-NoProfile", "-NonInteractive", "-Command", script],
                    env={**os.environ, "AGENTDOCXKIT_WORD_LAYOUT": json.dumps(request | change)},
                    timeout=15,
                )
                result = json.loads(raw)
                self.assertEqual(result["status"], "error")
                self.assertIn(reason, result["reason"])
