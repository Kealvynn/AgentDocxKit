"""Command-line arguments and result presentation."""

import argparse
import json
import os
import sys
from pathlib import Path

from agentdocxkit.audit import audit_document, validate_audit_options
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
    command.add_argument("--format", choices=("text", "json"), default="text", help="诊断和结果的输出格式")


def _arguments(argv: list[str] | None) -> argparse.Namespace:
    parser = argparse.ArgumentParser(prog="agentdocxkit", description="校验 Markdown 或分章项目并生成 Word 文档")
    parser.add_argument("--version", action="version", version=f"%(prog)s {__version__}")
    commands = parser.add_subparsers(dest="command", required=True)
    commands.add_parser("manage", help="管理 Windows CLI 与 Skill")
    for name, help_text in (("check", "校验输入"), ("build", "校验并生成 DOCX")):
        command = commands.add_parser(name, help=help_text)
        command.add_argument("source", type=Path, help="UTF-8 Markdown 或项目清单 TOML")
        command.add_argument("--profile", type=Path, metavar="PATH.toml", help="覆盖项目或内置版式")
        _output_format(command)
        command.add_argument("--show-profile", action="store_true", help="在 JSON 中展开合并后的版式")
        if name == "build":
            command.add_argument("-o", "--output", type=Path, required=True, help="目标 .docx 文件")
            command.add_argument("--force", action="store_true", help="允许替换已有 DOCX")
    audit = commands.add_parser("audit", help="读取成品 DOCX 的版式、Word 域和书签")
    audit.add_argument("document", type=Path, metavar="OUTPUT.docx")
    audit.add_argument("--source", type=Path, metavar="INPUT", help="与源稿比较章节、引用及外部封面内容")
    audit.add_argument("--profile", type=Path, metavar="PATH.toml", help="指定构建时使用的版式")
    audit.add_argument("--word", action="store_true", help="在桌面 Word 中只读检查实际排版")
    audit.add_argument("--require-word", action="store_true", help="要求 Word 实排检查实际运行并通过")
    audit.add_argument("--word-timeout", type=_timeout, default=WORD_TIMEOUT, metavar="SECONDS")
    _output_format(audit)
    refresh = commands.add_parser("refresh", help="在独立副本中刷新 Word 交叉引用和目录")
    refresh.add_argument("document", type=Path, metavar="INPUT.docx")
    refresh.add_argument("-o", "--output", type=Path, required=True, metavar="OUTPUT.docx")
    refresh.add_argument("--force", action="store_true", help="允许替换已有副本")
    _output_format(refresh)
    refresh.add_argument("--word-timeout", type=_timeout, default=WORD_TIMEOUT, metavar="SECONDS")
    args = parser.parse_args(argv)
    if getattr(args, "show_profile", False) and args.format != "json":
        parser.error("--show-profile 须与 --format json 一起使用")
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
    args = _arguments(argv)
    try:
        result = _execute(args)
        if args.format == "json":
            message = json.dumps(
                json_result(result, show_profile=getattr(args, "show_profile", False)), ensure_ascii=False
            )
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
        return RefreshOutcome(args.document.absolute(), result)
    if args.command == "audit":
        return audit_document(
            args.document,
            source=args.source,
            profile=args.profile,
            word=args.word,
            require_word=args.require_word,
            word_timeout=args.word_timeout,
        )
    return run(
        args.source, profile=args.profile, output=getattr(args, "output", None), force=getattr(args, "force", False)
    )
