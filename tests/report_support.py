"""Shared temporary reports, CLI calls and independent OOXML queries."""

import json
import unittest
from contextlib import redirect_stderr, redirect_stdout
from io import StringIO
from pathlib import Path
from tempfile import TemporaryDirectory
from zipfile import ZipFile

from docx import Document
from lxml import etree

from agentdocxkit.audit import audit_document
from agentdocxkit.cli import main
from agentdocxkit.pipeline import run

ROOT = Path(__file__).resolve().parents[1]
EXAMPLE = ROOT / "skills" / "agentdocxkit" / "assets" / "single-report"
COURSE = ROOT / "skills" / "agentdocxkit" / "assets" / "course-report"
SINGLE_PROFILE = EXAMPLE / "layout.toml"
ENGLISH_PROFILE = ROOT / "tests/fixtures/english-labels.toml"
NS = {
    "w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main",
    "m": "http://schemas.openxmlformats.org/officeDocument/2006/math",
    "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
}


def xpath(xml, expression):
    return xml.xpath(expression, namespaces=NS)


def part(path, name):
    with ZipFile(path) as archive:
        return etree.fromstring(archive.read(f"word/{name}.xml"))


class ReportCase(unittest.TestCase):
    source_name = "技术报告.md"

    def setUp(self):
        self.root = Path(self.enterContext(TemporaryDirectory())).resolve()
        self.source = self.root / self.source_name
        self.output = self.source.with_suffix(".docx")

    def build_verified(self, text="# One\n\nPlain"):
        """Establish a passing baseline before a test mutates the DOCX."""
        self.source.write_text(text, encoding="utf8")
        result = run(self.source, output=self.output, force=True)
        self.assertEqual(result.status, 0, result.diagnostics)
        audit = audit_document(self.output, source=self.source)
        self.assertEqual(audit.status, 0, audit.diagnostics)
        return Document(self.output)

    def write(self, source):
        self.source.write_text(source, encoding="utf-8-sig")

    def run_cli(self, command, *flags):
        arguments = [command, str(self.source), *flags]
        if command == "build":
            arguments += ["-o", str(self.output)]
        with redirect_stderr(StringIO()) as errors, redirect_stdout(StringIO()) as output:
            status = main(arguments)
        return status, errors.getvalue(), output.getvalue()

    def build(self, *flags):
        status, errors, _ = self.run_cli("build", *flags)
        self.assertEqual(status, 0, errors)
        return part(self.output, "document")

    def audit(self, path=None, *flags):
        with redirect_stdout(StringIO()) as output:
            status = main(["audit", str(path or self.output), "--format", "json", *flags])
        return status, json.loads(output.getvalue())
