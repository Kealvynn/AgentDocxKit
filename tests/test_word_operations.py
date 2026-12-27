import json
import os
import shutil
import subprocess
import sys
import unittest
from contextlib import redirect_stdout
from io import StringIO
from pathlib import Path
from unittest.mock import patch

from report_support import ReportCase

from agentdocxkit.cli import main
from agentdocxkit.word.desktop import refresh_document


class WordOperationsTests(ReportCase):
    def test_word_table_count_requires_all_body_tables(self):
        self.write("|a|\n|---|\n|1|\n\n|b|\n|---|\n|2|")
        self.source = self.root / "report.toml"
        self.write('schema_version=1\nsources=["技术报告.md"]\n[layout_checks]\ntable_splits=true')
        self.build()
        layout = {"headings": [], "status": "passed", "tables_checked": 1, "issues": []}
        with patch("agentdocxkit.audit.inspect_layout", return_value=layout):
            status, result = self.audit(None, "--source", str(self.source), "--require-word")
        self.assertEqual(status, 2)
        self.assertEqual(result["evidence"]["word_layout"]["issues"][0]["code"], "WORD_TABLE_COUNT")
        self.assertEqual(layout["issues"], [])
        self.assertEqual(layout["status"], "passed")

    @unittest.skipUnless(sys.platform == "win32", "Windows PowerShell")
    def test_powershell_ignores_search_path(self):
        from agentdocxkit.word.desktop import _powershell

        # Restoring all of os.environ erases existing empty variables on Windows.
        self.addCleanup(os.environ.__setitem__, "PATH", os.environ["PATH"])
        os.environ["PATH"] = str(self.root)
        (self.root / "powershell.exe").touch()
        path = Path(_powershell())
        self.assertTrue(path.is_absolute())
        self.assertNotEqual(path.parent, self.root)

    def test_word_status_precedence(self):
        self.write("Original.")
        self.build()
        flags = ("--source", str(self.source))
        error = {"status": "error", "reason": "Word timeout"}
        with patch("agentdocxkit.audit.inspect_layout", return_value=error) as inspect:
            status, result = self.audit(None, *flags)
            inspect.assert_not_called()
            self.assertEqual(status, 0)
            self.assertNotIn("word_layout", result["evidence"])
            status, result = self.audit(None, *flags, "--require-word")
            self.assertEqual(status, 1)
            self.assertEqual(result["evidence"]["structure_status"], "passed")
            self.assertEqual(result["evidence"]["word_layout"], error)
            self.write("Changed.")
            status, result = self.audit(None, *flags, "--require-word")
            self.assertEqual(status, 2)
            self.assertEqual(result["evidence"]["structure_status"], "failed")
            self.assertEqual(result["evidence"]["word_layout"], error)

    def test_toc_page_mismatch_is_independent_of_structure(self):
        self.write("# First\n\nText.\n\n# Second\n\nText.")
        self.build()
        headings = [
            {
                "style": "Heading 1",
                "title": title,
                "number": str(i),
                "toc": True,
                "level": 1,
                "page": i + 1,
                "display_page": i,
            }
            for i, title in enumerate(("First", "Second"), 1)
        ]
        entries = [{"text": h["number"] + h["title"], "display_page": h["display_page"]} for h in headings]
        layout = {"status": "passed", "headings": headings, "front_headings": [], "toc_entries": entries, "issues": []}
        flags = ("--source", str(self.source), "--require-word")
        with patch("agentdocxkit.audit.inspect_layout", return_value=layout):
            self.assertEqual(self.audit(None, *flags)[0], 0)
            # Missing entries must not pass just because Word omitted the same
            # heading from both sides of the comparison.
            headings[1]["toc"] = False
            layout["toc_entries"] = entries[:1]
            status, result = self.audit(None, *flags)
            self.assertEqual(status, 2)
            self.assertEqual(result["evidence"]["word_layout"]["issues"][0]["code"], "WORD_TOC_COUNT")
            headings[1]["toc"] = True
            layout["toc_entries"] = entries
            entries[1]["display_page"] = 9
            status, result = self.audit(None, *flags)
        self.assertEqual(status, 2)
        self.assertEqual(result["evidence"]["structure_status"], "passed")
        word = result["evidence"]["word_layout"]
        self.assertEqual(word["status"], "failed")
        self.assertEqual([issue["code"] for issue in word["issues"]], ["WORD_TOC_ENTRY"])
        self.assertEqual(layout["issues"], [])

    def test_word_unavailable_keeps_structure_result(self):
        self.write("# Heading\n\nText.\n")
        self.build()
        with patch(
            "agentdocxkit.audit.inspect_layout", return_value={"status": "skipped", "reason": "Word unavailable"}
        ):
            status, result = self.audit(None, "--source", str(self.source), "--word")
            strict_status, strict_result = self.audit(None, "--source", str(self.source), "--require-word")
        self.assertEqual(status, 0)
        self.assertEqual(strict_status, 2)
        self.assertEqual(strict_result["diagnostics"][-1]["code"], "DOCX_WORD_REQUIRED")
        self.assertEqual(strict_result["evidence"]["structure_status"], "passed")
        self.assertEqual(result["evidence"]["structure_status"], "passed")
        self.assertEqual(result["evidence"]["word_layout"]["status"], "skipped")
        self.assertIn("source_comparison", result["evidence"])

    def test_refresh_publishes_only_on_success_and_keeps_input(self):
        self.write("# Heading\n\nText.\n")
        self.build()
        candidate = self.root / "refreshed.docx"
        original = self.output.read_bytes()
        with patch(
            "agentdocxkit.word.desktop._run_word", return_value={"status": "skipped", "reason": "Word unavailable"}
        ):
            self.assertEqual(refresh_document(self.output, candidate)["status"], "skipped")
        self.assertFalse(candidate.exists())
        with patch("agentdocxkit.word.desktop._run_word", return_value={"status": "passed"}):
            self.assertEqual(refresh_document(self.output, candidate)["status"], "passed")
        self.assertEqual(self.output.read_bytes(), original)
        self.assertEqual(candidate.read_bytes(), original)
        with patch("agentdocxkit.word.desktop._run_word", return_value={"status": "error", "reason": "refresh failed"}):
            self.assertEqual(refresh_document(self.output, candidate, force=True)["status"], "error")
        self.assertEqual(candidate.read_bytes(), original)
        self.assertEqual(refresh_document(self.output, self.output, force=True)["status"], "error")

    def test_word_json_status_and_timeout(self):
        self.write("# Heading\n\nText.\n")
        _, _, checked = self.run_cli("check", "--format", "json")
        _, _, built = self.run_cli("build", "--format", "json")
        _, audited = self.audit(None, "--source", str(self.source))
        self.assertTrue(all(item["status"] == "ok" for item in (json.loads(checked), json.loads(built), audited)))
        skipped = {"status": "skipped", "reason": "Word unavailable"}
        candidate = self.root / "refreshed.docx"
        flags = ["refresh", str(self.output), "-o", str(candidate), "--format", "json", "--word-timeout", "12.5"]
        with patch("agentdocxkit.cli.refresh_document", return_value=skipped) as refresh:
            with redirect_stdout(StringIO()) as out:
                self.assertEqual(main(flags), 1)
            current = json.loads(out.getvalue())
            self.assertEqual((current["schema_version"], current["status"], current["output"]), (2, "error", None))
            self.assertEqual(current["word_refresh"]["status"], "skipped")
            refresh.assert_called_once_with(self.output, candidate, force=False, timeout=12.5)
        with patch("agentdocxkit.audit.inspect_layout", return_value=skipped) as inspect:
            status, result = self.audit(None, "--word", "--word-timeout", "12.5")
            self.assertEqual(
                (status, result["status"], result["evidence"]["word_layout"]["status"]), (0, "ok", "skipped")
            )
            inspect.assert_called_once()
            self.assertEqual(inspect.call_args.kwargs["timeout"], 12.5)

    def test_word_diagnostic_resolves_source_page_and_line(self):
        self.write("# Heading\n\nText.\n")
        self.build()
        issue = {"code": "WORD_PARAGRAPH_LINES", "source": "_adks0_3_P", "page": 4, "display_page": 2}
        with patch(
            "agentdocxkit.audit.inspect_layout",
            return_value={"headings": [{"style": "Heading 1", "number": "1"}], "status": "failed", "issues": [issue]},
        ):
            status, result = self.audit(None, "--source", str(self.source), "--word")
        self.assertEqual(status, 2)
        self.assertEqual(issue["source"], "_adks0_3_P")
        self.assertNotIn("path", issue)
        self.assertEqual(
            result["evidence"]["word_layout"]["issues"][0],
            {
                "code": "WORD_PARAGRAPH_LINES",
                "path": str(self.source),
                "line": 3,
                "page": 4,
                "display_page": 2,
            },
        )

    @unittest.skipUnless(sys.platform == "win32" and shutil.which("powershell.exe"), "Windows PowerShell")
    def test_low_integrity_skips_word_before_com_activation(self):
        groups = subprocess.check_output(["whoami.exe", "/groups", "/fo", "csv", "/nh"])
        if b'"S-1-16-4096"' not in groups:
            self.skipTest("requires a low-integrity Windows test process")
        self.write("正文")
        self.build()
        candidate = self.root / "review.docx"
        result = refresh_document(self.output, candidate, timeout=10)
        self.assertEqual(result["status"], "skipped")
        self.assertIn("Low integrity", result["reason"])
        self.assertFalse(candidate.exists())
        status, audit = self.audit(None, "--source", str(self.source), "--require-word", "--word-timeout", "10")
        self.assertEqual(status, 2)
        self.assertEqual(audit["evidence"]["structure_status"], "passed")
        self.assertEqual(audit["evidence"]["word_layout"]["status"], "skipped")

    def test_refresh_denied_staging_directory_fails_once(self):
        with (
            patch.object(Path, "mkdir", side_effect=PermissionError("denied")) as mkdir,
            patch("agentdocxkit.word.desktop._run_word") as word,
        ):
            result = refresh_document(self.output, self.root / "review.docx")
        self.assertEqual(result, {"status": "error", "reason": "denied"})
        mkdir.assert_called_once()
        word.assert_not_called()

    def test_refresh_preserves_timeout_when_cleanup_fails(self):
        self.output.write_bytes(b"draft")
        candidate = self.root / "review.docx"
        candidate.write_bytes(b"old")
        with (
            patch("agentdocxkit.word.desktop._run_word", return_value={"status": "error", "reason": "timeout"}),
            patch("agentdocxkit.word.desktop.shutil.rmtree", side_effect=PermissionError("locked")),
        ):
            result = refresh_document(self.output, candidate, force=True)
        self.assertIn("timeout", result["reason"])
        self.assertIn(".adk-refresh-", result["reason"])
        self.assertEqual(candidate.read_bytes(), b"old")

    def test_word_timeout_does_not_dump_script(self):
        from agentdocxkit.domain.project import LayoutChecks
        from agentdocxkit.word.desktop import inspect_layout

        timeout = subprocess.TimeoutExpired(["powershell", "private-script"], 20)
        with (
            patch("agentdocxkit.word.desktop.os", name="os") as system,
            patch("agentdocxkit.word.desktop._powershell", return_value="ps"),
            patch("agentdocxkit.word.desktop.subprocess.run", side_effect=timeout),
        ):
            system.name = "nt"
            result = inspect_layout(self.output, LayoutChecks(), front_matter=False, timeout=20)
        self.assertEqual(result["status"], "error")
        self.assertIn("20", result["reason"])
        self.assertNotIn("private-script", result["reason"])
