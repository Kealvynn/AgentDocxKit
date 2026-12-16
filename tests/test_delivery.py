"""Delivery checks against locally generated packages and CLI responses."""

import json
import struct
import subprocess
import sys
import unittest
from contextlib import redirect_stderr, redirect_stdout
from io import StringIO
from pathlib import Path
from tempfile import TemporaryDirectory
from unittest.mock import patch
from zipfile import ZipFile

from docx import Document
from docx.enum.style import WD_STYLE_TYPE
from docx.oxml.ns import qn

from agentdocxkit.audit import audit_document
from agentdocxkit.cli import _json_result, main
from agentdocxkit.pipeline import run
from agentdocxkit.word_layout import refresh_document


class DeliveryTests(unittest.TestCase):
    def setUp(self):
        temp = TemporaryDirectory()
        self.addCleanup(temp.cleanup)
        self.source = Path(temp.name) / "sample.md"
        self.path = self.source.with_suffix(".docx")
        self.source.write_text("# Heading\n\nText.", encoding="utf8")
        self.assertEqual(run(self.source, output=self.path).status, 0)

    def cli(self, expected, *args):
        result = subprocess.run(
            [sys.executable, "-m", "agentdocxkit", *args, "--format", "json"],
            capture_output=True,
            encoding="utf8",
            check=False,
        )
        self.assertEqual(result.stderr, "")
        self.assertEqual(result.returncode, expected, result.stdout)
        data = json.loads(result.stdout)
        self.assertEqual(data["status"], "error" if expected else "ok")
        return data

    def test_invalid_word_timeout(self):
        for command in (["audit", self.path], ["refresh", self.path, "-o", self.path]):
            for value in ("0", "-1", "nan", "inf", "86401", "bad"):
                with self.subTest(command=command[0], value=value), redirect_stderr(StringIO()) as err:
                    with self.assertRaises(SystemExit) as stopped:
                        main([*map(str, command), "--word-timeout", value])
                    self.assertEqual(stopped.exception.code, 2)
                    self.assertIn("--word-timeout", err.getvalue())

    def test_output_type(self):
        output = self.path.with_suffix(".txt")
        result = self.cli(2, "build", self.source, "-o", output)
        self.assertEqual(result["diagnostics"][-1]["code"], "OUTPUT_TYPE")
        self.assertFalse(output.exists())

    def test_output_conflict(self):
        before = self.source.read_bytes()
        result = self.cli(2, "build", self.source, "-o", self.source, "--force")
        self.assertEqual(self.source.read_bytes(), before)
        self.assertEqual(result["diagnostics"][-1]["code"], "OUTPUT_INPUT_CONFLICT")

    def test_refresh_cleanup_failure(self):
        output = self.path.with_name("review.docx")
        with (
            patch("agentdocxkit.word_layout._run_word", return_value={"status": "passed"}),
            patch("agentdocxkit.word_layout.shutil.rmtree", side_effect=PermissionError("busy")) as cleanup,
        ):
            result = refresh_document(self.path, output)
        self.assertEqual(result["status"], "error")
        self.assertIn(str(cleanup.call_args.args[0]), result["reason"])
        self.assertIn("busy", result["reason"])
        self.assertEqual(output.read_bytes(), self.path.read_bytes())

    def test_existing_outputs_are_protected(self):
        previous = self.path.read_bytes()
        self.source.write_text("replacement", encoding="utf8")
        result = self.cli(1, "build", self.source, "-o", self.path)
        self.assertEqual(result["diagnostics"][-1]["code"], "OUTPUT_EXISTS")
        self.assertEqual(self.path.read_bytes(), previous)
        other = self.path.with_name("review.docx")
        other.write_bytes(b"previous review")
        result = self.cli(1, "refresh", self.path, "-o", other)
        self.assertEqual(result["word_refresh"]["status"], "error")
        self.assertIn("--force", result["word_refresh"]["reason"])
        self.assertEqual(other.read_bytes(), b"previous review")
        self.assertEqual(self.path.read_bytes(), previous)
        self.cli(0, "build", self.source, "-o", self.path, "--force")
        self.assertEqual(Document(self.path).paragraphs[0].text, "replacement")

    def test_section_relationships(self):
        original = self.path.read_bytes()
        for kind in ("header", "footer"):
            for rid in ("missing", None, "wrong"):
                with self.subTest(kind=kind, rid=rid):
                    self.path.write_bytes(original)
                    doc = Document(self.path)
                    section = doc.sections[0]
                    section.header.paragraphs[0].text = "header"
                    section.footer.paragraphs[0].text = "footer"
                    node = section._sectPr.find(qn(f"w:{kind}Reference"))
                    key = qn("r:id")
                    if rid is None:
                        del node.attrib[key]
                    elif rid == "wrong":
                        other = "header" if kind == "footer" else "footer"
                        node.set(key, section._sectPr.find(qn(f"w:{other}Reference")).get(key))
                    else:
                        node.set(key, rid)
                    doc.save(self.path)
                    for source in (None, self.source):
                        result = audit_document(self.path, source=source)
                        self.assertEqual(result.status, 2)
                        self.assertEqual(result.evidence["structure_status"], "failed")
                        self.assertIn("DOCX_RELATIONSHIP_INVALID", {d.code for d in result.diagnostics})

    def test_inherited_and_empty_stories(self):
        doc = Document(self.path)
        section = doc.sections[0]
        section.first_page_header.paragraphs[0].text = "first"
        section.even_page_footer.paragraphs[0].text = "even"
        doc.add_section()
        doc.add_section().even_page_footer.is_linked_to_previous = False
        doc.save(self.path)
        self.assertEqual(audit_document(self.path).status, 0)

    def test_optional_and_required_style_names(self):
        doc = Document(self.path)
        extra = doc.styles.add_style("Extra", WD_STYLE_TYPE.PARAGRAPH)
        for style, expected in ((extra, 0), (doc.styles["Heading 1"], 2)):
            style.element.remove(style.element.find(qn("w:name")))
            doc.save(self.path)
            self.cli(expected, "audit", self.path, "--source", self.source)

    def test_zip_errors(self):
        raw = self.path.read_bytes()
        with ZipFile(self.path) as package:
            local = package.getinfo("word/document.xml").header_offset
            central = raw.index(b"word/document.xml", package.start_dir) - 46
        for fault in ("encrypted", "compression", "deflate", "crc"):
            with self.subTest(fault=fault):
                data = bytearray(raw)
                if fault == "encrypted":
                    data[central + 8] |= 1
                elif fault == "compression":
                    struct.pack_into("<H", data, central + 10, 99)
                elif fault == "deflate":
                    length, extra = struct.unpack_from("<HH", data, local + 26)
                    data[local + 30 + length + extra] |= 6
                else:
                    data[central + 16] ^= 1
                self.path.write_bytes(data)
                result = self.cli(1, "audit", self.path)
                self.assertEqual(result["diagnostics"][0]["code"], "DOCX_READ_FAILED")
                self.assertIsNone(result["evidence"])

    def test_refresh_cli_versions(self):
        for version in (1, 2):
            result = self.cli(1, "refresh", self.path, "-o", self.path, "--json-version", str(version))
            self.assertEqual(result["schema_version"], version)
            if version == 1:
                self.assertIn("reason", result)
                self.assertNotIn("word_refresh", result)
            else:
                self.assertEqual(result["word_refresh"]["status"], "error")
                self.assertIsNone(result["output"])

    def test_reserved_keys(self):
        for key in ("schema_version", "tool_version", "status"):
            with self.subTest(key=key), self.assertRaises(ValueError), redirect_stdout(StringIO()):
                _json_result(1, {key: "ok"})

    def test_unexpected_failure(self):
        for command, args in (
            ("check", []),
            ("build", ["-o", "x.docx"]),
            ("audit", []),
            ("refresh", ["-o", "x.docx"]),
            ("refresh", ["-o", "x.docx", "--json-version", "1"]),
        ):
            target = {"audit": "audit._inspect", "refresh": "cli.refresh_document"}.get(command, "cli.run")
            with (
                self.subTest(command=command),
                patch("agentdocxkit." + target, side_effect=RuntimeError("bug")),
                redirect_stdout(StringIO()) as out,
            ):
                self.assertEqual(main([command, str(self.path), *args, "--format", "json"]), 1)
                result = json.loads(out.getvalue())
                self.assertEqual(result["status"], "error")
                self.assertEqual(result["diagnostics"][0]["code"], "INTERNAL_ERROR")
                if command == "refresh" and "1" not in args:
                    self.assertEqual(result["word_refresh"]["status"], "error")
