"""Command-line arguments and result presentation."""

import argparse
import json
import os
import sys
from pathlib import Path

from agentdocxkit.audit import audit_document, validate_audit_options
from agentdocxkit.diagnostics import Diagnostic, Location
from agentdocxkit.pipeline import run
from agentdocxkit.presentation import json_result, report_text
from agentdocxkit.results import Outcome, RefreshOutcome, internal_failure
from agentdocxkit.word.desktop import WORD_TIMEOUT, refresh_document, validate_timeout

from . import __version__


def _timeout(value: str) -> float:
    seconds = float(value)
    try:
        validate_timeout(seconds)
    except ValueError as error:
        raise argparse.ArgumentTypeError(str(error)) from error
    return seconds


def _output_format(command: argparse.ArgumentParser) -> None:
    command.add_argument(
        "--format", choices=("text", "json"), default="text", help="Output format for diagnostics and results"
    )


def _arguments(argv: list[str] | None) -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        prog="agentdocxkit", description="Validate Markdown files or multi-file projects and generate Word documents"
    )
    parser.add_argument("--version", action="version", version=f"%(prog)s {__version__}")
    parser.set_defaults(show_profile=False, output=None, force=False)
    commands = parser.add_subparsers(dest="command", required=True)
    commands.add_parser("manage", help="Manage the Windows CLI and Skill")
    for name, help_text in (("check", "Validate input"), ("build", "Validate input and build a DOCX")):
        command = commands.add_parser(name, help=help_text)
        command.add_argument("source", type=Path, help="UTF-8 Markdown file or TOML project manifest")
        command.add_argument("--profile", type=Path, metavar="PATH.toml", help="Override the project or default layout")
        _output_format(command)
        command.add_argument("--show-profile", action="store_true", help="Include the resolved layout in JSON output")
        if name == "build":
            command.add_argument("-o", "--output", type=Path, required=True, help="Destination .docx file")
            command.add_argument("--force", action="store_true", help="Replace an existing DOCX")
    audit = commands.add_parser("audit", help="Inspect DOCX layout, Word fields and bookmarks")
    audit.add_argument("document", type=Path, metavar="OUTPUT.docx")
    audit.add_argument(
        "--source",
        type=Path,
        metavar="INPUT",
        help="Compare chapters, references and external cover content with the source",
    )
    audit.add_argument("--profile", type=Path, metavar="PATH.toml", help="Use the build layout")
    audit.add_argument("--word", action="store_true", help="Check pagination in desktop Word in read-only mode")
    audit.add_argument(
        "--require-word", action="store_true", help="Require the desktop Word layout check to run and pass"
    )
    audit.add_argument("--word-timeout", type=_timeout, default=WORD_TIMEOUT, metavar="SECONDS")
    _output_format(audit)
    refresh = commands.add_parser(
        "refresh", help="Update cross-references and the table of contents in a separate copy"
    )
    refresh.add_argument("document", type=Path, metavar="INPUT.docx")
    refresh.add_argument("-o", "--output", type=Path, required=True, metavar="OUTPUT.docx")
    refresh.add_argument("--force", action="store_true", help="Replace an existing copy")
    _output_format(refresh)
    refresh.add_argument("--word-timeout", type=_timeout, default=WORD_TIMEOUT, metavar="SECONDS")
    args = parser.parse_args(argv)
    if args.show_profile and args.format != "json":
        parser.error("--show-profile requires --format json")
    if args.command == "audit":
        try:
            validate_audit_options(args.source, args.profile)
        except ValueError as error:
            parser.error(str(error))
    return args


def main(argv: list[str] | None = None) -> int:
    if os.name == "nt":
        for stream in (sys.stdout, sys.stderr):
            if not stream.isatty() and hasattr(stream, "reconfigure"):
                stream.reconfigure(encoding="utf-8", errors="replace")
    tokens = sys.argv[1:] if argv is None else argv
    if tokens[:1] == ["manage"]:
        from agentdocxkit.manage import main as manage

        return manage(tokens[1:])
    args = _arguments(tokens)
    try:
        result = _execute(args)
        if args.format == "json":
            message = json.dumps(json_result(result, show_profile=args.show_profile), ensure_ascii=False)
    except Exception as error:
        path = args.document if args.command in ("audit", "refresh") else args.source
        result = internal_failure(args.command, path, error)
        if args.format == "json":
            message = json.dumps(json_result(result), ensure_ascii=False)
    if args.format == "json":
        print(message)
    else:
        report_text(result)
    return result.status


def _execute(args: argparse.Namespace) -> Outcome:
    if args.command == "refresh":
        result = refresh_document(args.document, args.output, force=args.force, timeout=args.word_timeout)
        warnings: tuple[Diagnostic, ...] = ()
        if result["status"] == "passed" and (message := result.pop("cleanup_warning", None)):
            warnings = (Diagnostic(Location(args.output.absolute()), message, "REFRESH_CLEANUP", severity="warning"),)
        return RefreshOutcome(args.document.absolute(), result, warnings)
    if args.command == "audit":
        return audit_document(
            args.document,
            source=args.source,
            profile=args.profile,
            word=args.word,
            require_word=args.require_word,
            word_timeout=args.word_timeout,
        )
    return run(args.source, profile=args.profile, output=args.output, force=args.force)
