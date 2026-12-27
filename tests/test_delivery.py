"""Delivery checks against locally generated packages and CLI responses."""

import json
import struct
import subprocess
import sys
from contextlib import redirect_stderr, redirect_stdout
from io import StringIO
from unittest.mock import patch
from zipfile import ZipFile

from docx import Document
from docx.enum.style import WD_STYLE_TYPE
from docx.oxml.ns import qn
from PIL import Image
from report_support import ReportCase

from agentdocxkit import __version__
from agentdocxkit.audit import audit_document
from agentdocxkit.cli import main
from agentdocxkit.pipeline import run
from agentdocxkit.presentation import json_result
from agentdocxkit.results import RefreshOutcome


class DeliveryTests(ReportCase):
    source_name = "sample.md"

    def setUp(self):
        super().setUp()
        self.source.write_text("# Heading\n\nText.", encoding="utf8")
        self.assertEqual(run(self.source, output=self.output).status, 0)

    def cli(self, expected, *args):
        # Reuse the interpreter for the input matrix. Exercise process boundaries
        # separately for every command in test_cli_success_and_missing_inputs.
        with redirect_stdout(StringIO()) as stdout, redirect_stderr(StringIO()) as stderr:
            status = main([*map(str, args), "--format", "json"])
        self.assertEqual(stderr.getvalue(), "")
        self.assertEqual(status, expected, stdout.getvalue())
        return self.assert_json_contract(args[0], expected, stdout.getvalue())

    def cli_process(self, expected, *args):
        result = subprocess.run(
            [sys.executable, "-m", "agentdocxkit", *args, "--format", "json"],
            capture_output=True,
            encoding="utf8",
            check=False,
        )
        self.assertEqual(result.stderr, "")
        self.assertEqual(result.returncode, expected, result.stdout)
        return self.assert_json_contract(args[0], expected, result.stdout)

    def assert_json_contract(self, command, expected, stdout):
        data = json.loads(stdout)
        self.assertEqual(data["status"], "error" if expected else "ok")
        self.assertEqual(data["schema_version"], 2 if command == "refresh" else 1)
        self.assertEqual(data["tool_version"], __version__)
        self.assertIsInstance(data["input"], str)
        if command != "refresh":
            self.assertIsInstance(data["diagnostics"], list)
            for issue in data["diagnostics"]:
                for key in ("code", "message", "path", "severity"):
                    self.assertIsInstance(issue[key], str)
        if command in ("check", "build"):
            self.assertIsInstance(data["sources"], list)
            self.assertIsInstance(data["profile"], (dict, type(None)))
        if command == "audit":
            self.assertIsInstance(data["evidence"], (dict, type(None)))
        elif command == "check" or expected:
            self.assertIsNone(data["output"])
        else:
            self.assertIsInstance(data["output"], str)
        if command == "refresh":
            self.assertIn(data["word_refresh"]["status"], ("error", "skipped") if expected else ("passed",))
        return data

    def test_cli_success_and_missing_inputs(self):
        output = self.output.with_name("candidate.docx")
        for command, path, flags in (
            ("check", self.source, []),
            ("build", self.source, ["-o", output]),
            ("audit", self.output, ["--source", self.source]),
            ("refresh", self.output, ["-o", self.output.with_name("review.docx")]),
        ):
            with self.subTest(command=command):
                self.cli_process(1, command, path.with_name("missing" + path.suffix), *flags)
                if command != "refresh":
                    self.cli_process(0, command, path, *flags)

    def test_cli_usage_errors_are_stderr_only(self):
        for command in ("check", "build", "refresh", "audit"):
            with (
                self.subTest(command=command),
                redirect_stdout(StringIO()) as out,
                redirect_stderr(StringIO()) as err,
                self.assertRaises(SystemExit) as stopped,
            ):
                main([command, "--format", "json"])
            self.assertEqual(stopped.exception.code, 2)
            self.assertEqual(out.getvalue(), "")
            self.assertIn(command, err.getvalue())

    def test_cli_word_outcomes(self):
        skipped = {"status": "skipped", "reason": "Word unavailable"}
        passed = {"status": "passed", "pages": 1, "reference_fields": 0, "sequence_fields": 0, "tables_of_contents": 0}
        output = self.output.with_name("review.docx")
        for command, flags, response, expected in (
            ("refresh", ["-o", output], skipped, 1),
            ("refresh", ["-o", output], passed, 0),
            ("audit", ["--word"], skipped, 0),
            ("audit", ["--require-word"], skipped, 2),
        ):
            with (
                self.subTest(command=command, flags=flags, expected=expected),
                patch("agentdocxkit.word.desktop._run_word", return_value=response.copy()),
                redirect_stdout(StringIO()) as out,
                redirect_stderr(StringIO()) as err,
            ):
                status = main([command, str(self.output), *map(str, flags), "--format", "json"])
                self.assertEqual(status, expected)
                self.assertEqual(err.getvalue(), "")
                data = self.assert_json_contract(command, expected, out.getvalue())
                if command == "refresh":
                    self.assertEqual(output.exists(), expected == 0)
                    self.assertEqual(data["word_refresh"]["status"], response["status"])
                else:
                    self.assertEqual(data["evidence"]["structure_status"], "passed")
                    self.assertEqual(data["evidence"]["word_layout"]["status"], "skipped")
                    if expected:
                        self.assertEqual(data["diagnostics"][-1]["code"], "DOCX_WORD_REQUIRED")
                self.assertFalse(list(self.output.parent.glob(".adk-*")))

    def test_audit_profile_requires_source(self):
        profile = self.source.with_suffix(".toml")
        for path in (self.output, self.output.with_name("absent.docx")):
            with self.assertRaisesRegex(ValueError, "--profile.*--source"):
                audit_document(path, profile=profile)
        stderr = StringIO()
        with redirect_stderr(stderr), self.assertRaises(SystemExit) as error:
            main(["audit", str(self.output), "--profile", str(profile)])
        self.assertEqual(error.exception.code, 2)
        self.assertIn("--profile requires --source", stderr.getvalue())
        self.assertEqual(audit_document(self.output).status, 0)
        self.assertEqual(audit_document(self.output, source=self.source).status, 0)
        self.assertNotEqual(audit_document(self.output, source=self.source, profile=profile).status, 0)
        profile.write_text("schema_version=1", encoding="utf8")
        self.assertEqual(audit_document(self.output, source=self.source, profile=profile).status, 0)
        profile.write_text("schema_version=1\n[page]\nleft_cm=2", encoding="utf8")
        result = audit_document(self.output, source=self.source, profile=profile)
        self.assertIn("DOCX_PROFILE_MISMATCH", [issue.code for issue in result.diagnostics])

    def test_style_attributes_have_the_same_diagnostic_in_all_interfaces(self):
        for tag, key, bad in (
            ("ind", "firstLineChars", "abc"),
            ("ind", "firstLineChars", "9999999999"),
            ("spacing", "line", "9999999999"),
            ("sz", "val", "abc"),
            ("jc", "val", "invalid"),
        ):
            with self.subTest(tag=tag, key=key):
                doc = Document(self.output)
                attribute = doc.styles["Normal"].element.xpath(".//w:" + tag)[0]
                attribute.set(qn("w:" + key), bad)
                path = self.output.with_name("broken.docx")
                doc.save(path)
                original = path.read_bytes()
                result = audit_document(path)
                self.assertEqual(result.status, 2)
                issue = result.diagnostics[0]
                self.assertEqual(issue.code, "DOCX_ATTRIBUTE_INVALID")
                for value in ("/word/styles.xml", "Normal", tag, key, bad):
                    self.assertIn(value, issue.message)
                response = self.cli(2, "audit", path)
                self.assertEqual(response["diagnostics"][0]["message"], issue.message)
                err = StringIO()
                with redirect_stdout(StringIO()), redirect_stderr(err):
                    self.assertEqual(main(["audit", str(path)]), 2)
                self.assertIn(issue.message, err.getvalue())
                self.assertEqual(original, path.read_bytes())

    def test_missing_picture_payload_is_not_a_valid_image(self):
        png = self.output.with_suffix(".png")
        Image.new("RGB", (8, 8), "green").save(png)
        doc = Document(self.output)
        doc.add_picture(str(png))
        blip = doc.element.xpath("//pic:blipFill/a:blip")[0]
        blip.getparent().remove(blip)
        doc.save(self.output)
        result = audit_document(self.output)
        self.assertIn("DOCX_IMAGE_MISSING", {d.code for d in result.diagnostics})
        self.assertEqual(result.evidence["objects"]["images"], 0)

    def test_bad_attributes(self):
        for tag, key in [
            ("spacing", "line"),
            ("spacing", "lineRule"),
            ("pgSz", "w"),
            ("pgNumType", "start"),
            ("pgMar", "left"),
            ("gridSpan", "val"),
        ]:
            doc = Document()
            if tag == "spacing":
                node = doc.add_paragraph()._p.get_or_add_pPr().get_or_add_spacing()
            elif tag == "gridSpan":
                node = doc.add_table(1, 1).cell(0, 0)._tc.get_or_add_tcPr().get_or_add_gridSpan()
            else:
                node = doc.sections[0]._sectPr.makeelement(qn("w:" + tag))
                doc.sections[0]._sectPr.append(node)
            node.set(qn("w:" + key), "bad")
            doc.save(self.output)
            result = self.cli(2, "audit", self.output)
            self.assertEqual(result["diagnostics"][0]["code"], "DOCX_ATTRIBUTE_INVALID")
            self.assertIn("objects", result["evidence"])

    def test_extreme_inputs(self):
        huge = "1" * 5000
        for text in [
            "*" * 2000 + "x" + "*" * 2000,
            "+++\ntitle=" + huge + "\n+++",
            "+++\ntitle=" + "[" * 500 + "1" + "]" * 500 + "\n+++",
            "# Test\n\n{: toc=" + huge + "}",
        ]:
            self.source.write_text(text, encoding="utf8")
            result = run(self.source)
            self.assertEqual(result.status, 2, result)
            self.assertTrue(result.diagnostics[0].location.line)
            self.cli(2, "check", self.source)

    def test_layout_scope(self):
        result = audit_document(self.output)
        self.assertNotIn("word_layout", result.evidence)
        self.assertFalse(result.evidence["layout_checks"]["table_splits"])
        with patch("agentdocxkit.audit.inspect_layout", return_value={"status": "skipped", "reason": "offline"}):
            result = audit_document(self.output, word=True)
            self.assertEqual(result.evidence["word_layout"]["status"], "skipped")
            self.assertTrue(result.evidence["layout_checks"]["blank_pages"])

    def test_vectors(self):
        for data, code in [
            (bytes.fromhex("d7cdc69a"), "IMAGE_UNVERIFIED"),
            (bytes([1, 0, 0, 0]) + bytes(36) + b" EMF", "IMAGE_UNVERIFIED"),
            (bytes.fromhex("89504e470d0a1a0a"), "IMAGE_INVALID"),
            (bytes.fromhex("ffd8ffe0"), "IMAGE_INVALID"),
        ]:
            self.source.with_name("x.png").write_bytes(data)
            self.source.write_text("![a](x.png)", encoding="utf8")
            self.assertIn(code, [d.code for d in run(self.source).diagnostics])

            path = self.source.with_name("valid.png")
            Image.new("RGB", (5, 5)).save(path)
            doc = Document()
            doc.add_picture(str(path))
            part = next(p for p in doc.part.related_parts.values() if p.content_type == "image/png")
            part._blob = data
            doc.save(self.output)
            result = audit_document(self.output)
            self.assertEqual(result.status, 2)
            self.assertIn("DOCX_" + code, [d.code for d in result.diagnostics])

    def test_page_start_policy(self):
        for start in (None, 0, 1):
            profile = self.source.with_suffix(".toml")
            profile.write_text(
                "schema_version=1\n[footer]\n" + ("" if start is None else f"start_page={start}"), encoding="utf8"
            )
            self.assertEqual(run(self.source, profile=profile, output=self.output, force=True).status, 0)
            result = audit_document(self.output, source=self.source, profile=profile)
            self.assertEqual(result.status, 0)
            self.assertEqual(result.evidence["sections"][-1].get("start_page"), None if start == 0 else 1)
            if start == 0:
                doc = Document(self.output)
                section = doc.sections[-1]._sectPr
                section.append(section.makeelement(qn("w:pgNumType"), {qn("w:start"): "1"}))
                doc.save(self.output)
                result = audit_document(self.output, source=self.source, profile=profile)
                self.assertIn("DOCX_BODY_PAGINATION", [d.code for d in result.diagnostics])

    def test_invalid_word_timeout(self):
        for command in (["audit", self.output], ["refresh", self.output, "-o", self.output]):
            for value in ("0", "-1", "nan", "inf", "86401", "bad"):
                with self.subTest(command=command[0], value=value), redirect_stderr(StringIO()) as err:
                    with self.assertRaises(SystemExit) as stopped:
                        main([*map(str, command), "--word-timeout", value])
                    self.assertEqual(stopped.exception.code, 2)
                    self.assertIn("--word-timeout", err.getvalue())

    def test_output_type(self):
        output = self.output.with_suffix(".txt")
        result = self.cli(2, "build", self.source, "-o", output)
        self.assertEqual(result["diagnostics"][-1]["code"], "OUTPUT_TYPE")
        self.assertFalse(output.exists())

    def test_output_conflict(self):
        before = self.source.read_bytes()
        result = self.cli(2, "build", self.source, "-o", self.source, "--force")
        self.assertEqual(self.source.read_bytes(), before)
        self.assertEqual(result["diagnostics"][-1]["code"], "OUTPUT_INPUT_CONFLICT")

    def test_refresh_cleanup_failure(self):
        output = self.output.with_name("review.docx")
        with (
            patch("agentdocxkit.word.desktop._run_word", return_value={"status": "passed"}),
            patch("agentdocxkit.word.desktop.shutil.rmtree", side_effect=PermissionError("busy")) as cleanup,
        ):
            result = self.cli(0, "refresh", self.output, "-o", output)
        self.assertEqual(result["output"], str(output))
        (warning,) = result["diagnostics"]
        self.assertEqual(warning["severity"], "warning")
        self.assertIn(str(cleanup.call_args.args[0]), warning["message"])
        self.assertIn("busy", warning["message"])
        self.assertEqual(output.read_bytes(), self.output.read_bytes())

    def test_image_prefixes_are_rejected_before_io(self):
        from agentdocxkit.diagnostics import Location
        from agentdocxkit.ooxml.images import ImageCache

        with patch("pathlib.Path.resolve", side_effect=AssertionError):
            for name in ("//host/a", r"\\host\a", r"\\?\C:\a", r"\\.\device"):
                _, issue = ImageCache().load(Location(self.source), name, 1)
                self.assertEqual(issue.code, "IMAGE_INVALID")

    def test_unexpected_drawings_and_role_changes(self):
        from docx.oxml import OxmlElement

        pic = self.root / "logo.png"
        Image.new("RGB", (8, 8)).save(pic)
        self.build_verified("1. First\n\n   > Quoted\n\n2. Next\n\n| A | B |\n|---|---|\n| a | b |\n\n~~~\nx\n~~~")
        original = self.output.read_bytes()
        for index in range(3):
            for change in ("drawing", "style", "picture"):
                self.output.write_bytes(original)
                doc = Document(self.output)
                para = (
                    next(p for p in doc.paragraphs if p.text == "Quoted")
                    if index == 0
                    else doc.tables[index - 1].cell(0, 0).paragraphs[0]
                )
                if change == "style":
                    self.assertEqual(para.style.name, ["ADK Quote", "ADK Table Text", "ADK Code"][index])
                    para.style = "Normal"
                elif change == "drawing":
                    para.add_run()._r.append(OxmlElement("w:drawing"))
                else:
                    para.add_run().add_picture(str(pic))
                doc.save(self.output)
                result = audit_document(self.output, source=self.source)
                self.assertEqual(result.status, 2, (index, change, result.diagnostics))

    def test_drawing_in_merged_continuation(self):
        from docx.oxml import OxmlElement

        doc = self.build_verified("| a | b |\n|---|---|\n| X | 1 |\n| | 2 |\n\n{: merge_first_column=true }")
        cell = doc.tables[0]._tbl.tr_lst[2].tc_lst[0]
        cell.p_lst[0].add_r().append(OxmlElement("w:drawing"))
        doc.save(self.output)
        audit = audit_document(self.output, source=self.source)
        self.assertIn("DOCX_SOURCE_UNSUPPORTED_CONTENT", [issue.code for issue in audit.diagnostics])

    def test_external_picture(self):
        from docx.opc.constants import RELATIONSHIP_TYPE as RT

        pic = self.root / "logo.png"
        Image.new("RGB", (8, 8)).save(pic)
        doc = self.build_verified("![logo](logo.png)")
        blip = doc.element.xpath("//a:blip")[0]
        del blip.attrib[qn("r:embed")]
        blip.set(qn("r:link"), doc.part.relate_to("https://example.invalid/logo", RT.IMAGE, is_external=True))
        doc.save(self.output)
        self.assertIn("DOCX_IMAGE_UNVERIFIED", [i.code for i in audit_document(self.output).diagnostics])

    def test_source_marks_in_list_and_code(self):
        doc = self.build_verified('1. Alpha\n2. Beta\n\n~~~\nline\n~~~\n\n{: id="code:demo", caption="A sample" }')
        names = doc.element.xpath('//w:bookmarkStart[starts-with(@w:name,"_ADKS")]/@w:name')
        self.assertEqual(len(names), len(set(names)))
        self.assertCountEqual([n.split("_", 2)[2] for n in names], ["1_p", "2_p", "4_p", "4_c"])

        begin = doc.element.xpath('//w:fldChar[@w:fldCharType="begin"]')[0]
        begin.set(qn("w:fldLock"), "true")
        doc.save(self.output)
        result = audit_document(self.output, source=self.source)
        (issue,) = (item for item in result.diagnostics if item.code == "DOCX_FIELD_SEMANTICS")
        self.assertEqual((issue.location.path, issue.location.line), (self.source, 4))

    def test_owned_styles_and_math(self):
        self.write(r"# Heading $\text{test}$")
        profile = self.root / "style.toml"
        profile.write_text('schema_version=1\n[headings]\nbold=false\neast_asia_font="Arial"', encoding="utf8")
        self.build("--profile", str(profile), "--force")
        doc = Document(self.output)
        self.assertFalse(doc.styles["Heading 1"].font.cs_bold)
        self.assertFalse(doc.styles["Subtitle"].font.cs_italic)
        for name in ("Title", "Subtitle"):
            self.assertFalse(doc.styles[name].element.xpath("./w:rPr/w:kern|./w:rPr/w:spacing|./w:pPr/w:numPr"))
        self.assertEqual(doc.element.xpath("//m:r/w:rPr/w:rFonts/@w:eastAsia"), ["Arial"])

    def test_existing_outputs_are_protected(self):
        previous = self.output.read_bytes()
        self.source.write_text("replacement", encoding="utf8")
        result = self.cli(1, "build", self.source, "-o", self.output)
        self.assertEqual(result["diagnostics"][-1]["code"], "OUTPUT_EXISTS")
        self.assertEqual(self.output.read_bytes(), previous)
        other = self.output.with_name("review.docx")
        other.write_bytes(b"previous review")
        result = self.cli(1, "refresh", self.output, "-o", other)
        self.assertEqual(result["word_refresh"]["status"], "error")
        self.assertIn("--force", result["word_refresh"]["reason"])
        self.assertEqual(other.read_bytes(), b"previous review")
        self.assertEqual(self.output.read_bytes(), previous)
        self.cli(0, "build", self.source, "-o", self.output, "--force")
        self.assertEqual(Document(self.output).paragraphs[0].text, "replacement")

    def test_section_relationships(self):
        original = self.output.read_bytes()
        for kind in ("header", "footer"):
            for rid in ("missing", None, "wrong"):
                with self.subTest(kind=kind, rid=rid):
                    self.output.write_bytes(original)
                    doc = Document(self.output)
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
                    doc.save(self.output)
                    for source in (None, self.source):
                        result = audit_document(self.output, source=source)
                        self.assertEqual(result.status, 2)
                        self.assertEqual(result.evidence["structure_status"], "failed")
                        self.assertIn("DOCX_RELATIONSHIP_INVALID", {d.code for d in result.diagnostics})

    def test_inherited_and_empty_stories(self):
        doc = Document(self.output)
        section = doc.sections[0]
        section.first_page_header.paragraphs[0].text = "first"
        section.even_page_footer.paragraphs[0].text = "even"
        doc.add_section()
        doc.add_section().even_page_footer.is_linked_to_previous = False
        doc.save(self.output)
        self.assertEqual(audit_document(self.output).status, 0)

    def test_optional_and_required_style_names(self):
        doc = Document(self.output)
        extra = doc.styles.add_style("Extra", WD_STYLE_TYPE.PARAGRAPH)
        for style, expected in ((extra, 0), (doc.styles["Heading 1"], 2)):
            style.element.remove(style.element.find(qn("w:name")))
            doc.save(self.output)
            self.cli(expected, "audit", self.output, "--source", self.source)

    def test_zip_errors(self):
        raw = self.output.read_bytes()
        with ZipFile(self.output) as package:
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
                self.output.write_bytes(data)
                result = self.cli(1, "audit", self.output)
                self.assertEqual(result["diagnostics"][0]["code"], "DOCX_READ_FAILED")
                self.assertIsNone(result["evidence"])

    def test_refresh_json_contract(self):
        result = self.cli(1, "refresh", self.output, "-o", self.output)
        self.assertEqual(result["schema_version"], 2)
        self.assertEqual(result["word_refresh"]["status"], "error")
        self.assertIsNone(result["output"])
        for version in ("1", "2"):
            with redirect_stderr(StringIO()) as err, self.assertRaises(SystemExit) as error:
                main(["refresh", str(self.output), "-o", str(self.output), "--json-version", version])
            self.assertEqual(error.exception.code, 2)
            self.assertIn("--json-version", err.getvalue())

    def test_reserved_keys(self):
        payload = {"status": "passed", "schema_version": 99, "tool_version": "other"}
        data = json_result(RefreshOutcome(self.output, payload))
        self.assertEqual((data["status"], data["schema_version"], data["tool_version"]), ("ok", 2, __version__))
        self.assertEqual(data["word_refresh"], payload)

    def test_unexpected_failure(self):
        for command, args in (
            ("check", []),
            ("build", ["-o", "x.docx"]),
            ("audit", []),
            ("refresh", ["-o", "x.docx"]),
        ):
            target = {"audit": "audit.inspect_document", "refresh": "cli.refresh_document"}.get(command, "cli.run")
            with (
                self.subTest(command=command),
                patch("agentdocxkit." + target, side_effect=RuntimeError("bug")),
                redirect_stdout(StringIO()) as out,
            ):
                self.assertEqual(main([command, str(self.output), *args, "--format", "json"]), 1)
                result = json.loads(out.getvalue())
                self.assertEqual(result["status"], "error")
                self.assertEqual(result["diagnostics"][0]["code"], "INTERNAL_ERROR")
                self.assertEqual(result["schema_version"], 2 if command == "refresh" else 1)
                if command == "refresh":
                    self.assertEqual(result["word_refresh"]["status"], "error")
