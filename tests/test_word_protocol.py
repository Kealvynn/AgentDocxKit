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
from agentdocxkit.word_layout import _powershell, _word_response, refresh_document

REFRESH = dict(
    protocol=1,
    operation="refresh",
    status="passed",
    pages=1,
    sequence_fields=0,
    reference_fields=0,
    tables_of_contents=0,
)
AUDIT = dict(
    protocol=1,
    operation="audit",
    status="passed",
    pages=1,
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
    def test_invalid_refresh_never_replaces_destination(self):
        with TemporaryDirectory() as directory, patch("agentdocxkit.word_layout._powershell", return_value="ps"):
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
                    {"tables_of_contents": -1},
                    {"status": "skipped", "reason": ""},
                )
            )
            invalid.extend(json.dumps({k: v for k, v in REFRESH.items() if k != key}) for key in REFRESH)
            for raw in invalid:
                with (
                    self.subTest(raw=raw),
                    patch(
                        "agentdocxkit.word_layout.subprocess.run",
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
                patch("agentdocxkit.word_layout._run_word", return_value={"status": "passed"}),
                patch.object(Path, "replace", side_effect=PermissionError("locked")),
            ):
                result = refresh_document(source, target, force=True)
            self.assertEqual(result, {"status": "error", "reason": "locked"})
            self.assertEqual(target.read_bytes(), b"old")
            self.assertFalse(list(target.parent.glob(".adk-refresh-*")))

    def test_audit_response_contract(self):
        for key in AUDIT:
            with self.subTest(key=key), self.assertRaises(ValueError):
                _word_response(json.dumps({k: v for k, v in AUDIT.items() if k != key}), "audit")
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
            {"issues": [{"code": "X"}]},
            {"toc_entries": [{"text": "x", "display_page": True}]},
            {"status": "failed"},
            {"sections": [1]},
            {"body_start_page": 2},
        ):
            with self.subTest(change=change), self.assertRaises(ValueError):
                _word_response(json.dumps(AUDIT | change), "audit")
        for status, severity in (("failed", "error"), ("passed", "warning")):
            result = _word_response(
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
            with patch("agentdocxkit.word_layout._powershell", return_value=None):
                for strict in (False, True):
                    result = audit_document(draft, word=True, require_word=strict)
                    self.assertEqual(result.status, 2 if strict else 0)
                    self.assertEqual(result.evidence["word_layout"]["status"], "skipped")
            with (
                patch("agentdocxkit.word_layout._powershell", return_value="ps"),
                patch(
                    "agentdocxkit.word_layout.subprocess.run",
                    return_value=subprocess.CompletedProcess([], 0, '{"status":"passed"}', ""),
                ),
            ):
                result = audit_document(draft, word=True)
                self.assertEqual(result.status, 1)
                self.assertEqual(result.evidence["structure_status"], "passed")
                self.assertEqual(result.evidence["word_layout"]["status"], "error")

    @unittest.skipUnless(_powershell(), "Windows PowerShell")
    def test_powershell_rejects_bad_requests_before_com(self):
        script = files("agentdocxkit").joinpath("word_layout.ps1").read_text(encoding="utf8")
        request = dict(protocol=1, operation="audit", path="invalid", deadline=1234567890123, timeout=0.1)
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
