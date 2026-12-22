"""Command-line arguments and result presentation."""

import argparse
import json
import os
import sys
from math import isfinite
from pathlib import Path

from . import __version__
from .audit import AuditResult, audit_document, validate_audit_options
from .diagnostics import Diagnostic, Location
from .pipeline import Result, run
from .word_layout import WORD_TIMEOUT, refresh_document


def _timeout(value: str) -> float:
    seconds = float(value)
    if not isfinite(seconds) or not 0 < seconds <= 86400:
        raise argparse.ArgumentTypeError("Word 超时须大于 0 且不超过 86400 秒")
    return seconds


def _arguments(argv: list[str] | None) -> argparse.Namespace:
    parser = argparse.ArgumentParser(prog="agentdocxkit", description="校验 Markdown 或分章项目并生成 Word 文档")
    parser.add_argument("--version", action="version", version=f"%(prog)s {__version__}")
    commands = parser.add_subparsers(dest="command", required=True)
    for name, help_text in (("check", "校验输入"), ("build", "校验并生成 DOCX")):
        command = commands.add_parser(name, help=help_text)
        command.add_argument("source", type=Path, help="UTF-8 Markdown 或项目清单 TOML")
        command.add_argument("--profile", type=Path, metavar="PATH.toml", help="覆盖项目或内置版式")
        command.add_argument("--format", choices=("text", "json"), default="text", help="诊断和结果的输出格式")
        command.add_argument("--show-profile", action="store_true", help="在 JSON 中展开合并后的版式")
        if name == "build":
            command.add_argument("-o", "--output", type=Path, required=True, help="目标 .docx 文件")
            command.add_argument("--force", action="store_true", help="允许替换已有 DOCX")
    audit = commands.add_parser("audit", help="读取成品 DOCX 的版式、Word 域和书签")
    audit.add_argument("document", type=Path, metavar="OUTPUT.docx")
    audit.add_argument("--source", type=Path, metavar="INPUT", help="与原 Markdown 或项目清单比较引用")
    audit.add_argument("--profile", type=Path, metavar="PATH.toml", help="指定构建时使用的版式")
    audit.add_argument("--word", action="store_true", help="在桌面 Word 中只读检查实际排版")
    audit.add_argument("--require-word", action="store_true", help="要求 Word 实排检查实际运行并通过")
    audit.add_argument("--word-timeout", type=_timeout, default=WORD_TIMEOUT, metavar="SECONDS")
    audit.add_argument("--format", choices=("text", "json"), default="text", help="检查结果的输出格式")
    refresh = commands.add_parser("refresh", help="在独立副本中刷新 Word 交叉引用和目录")
    refresh.add_argument("document", type=Path, metavar="INPUT.docx")
    refresh.add_argument("-o", "--output", type=Path, required=True, metavar="OUTPUT.docx")
    refresh.add_argument("--force", action="store_true", help="允许替换已有副本")
    refresh.add_argument("--format", choices=("text", "json"), default="text", help="更新结果的输出格式")
    refresh.add_argument("--word-timeout", type=_timeout, default=WORD_TIMEOUT, metavar="SECONDS")
    refresh.add_argument("--json-version", type=int, choices=(1, 2), default=2, help="选择刷新 JSON 协议版本，1 为旧版")
    args = parser.parse_args(argv)
    if getattr(args, "show_profile", False) and args.format != "json":
        parser.error("--show-profile 须与 --format json 一起使用")
    if args.command == "audit":
        try:
            validate_audit_options(args.source, args.profile)
        except ValueError as error:
            parser.error(str(error))
    return args


def _diagnostics(issues: tuple[Diagnostic, ...]) -> list[dict]:
    return [
        {
            "code": issue.code,
            "severity": issue.severity,
            "path": str(issue.location.path),
            "line": issue.location.line,
            "message": issue.message,
            "hint": issue.hint,
        }
        for issue in issues
    ]


def _json_result(status: int, payload: dict, *, version: int = 1) -> None:
    _emit_json("error" if status else "ok", payload, version)


def _emit_json(status: str, payload: dict, version: int) -> None:
    envelope = {"schema_version": version, "tool_version": __version__, "status": status}
    if envelope.keys() & payload.keys():
        raise ValueError("JSON payload 包含保留字段")
    print(json.dumps(envelope | payload, ensure_ascii=False))


def _report(result: Result, output_format: str, *, show_profile: bool) -> None:
    if output_format == "json":
        profile: dict[str, object] | None = None
        if result.profile_fingerprint is not None or result.profile is not None:
            profile = {
                "path": str(result.profile) if result.profile is not None else None,
                "fingerprint": result.profile_fingerprint,
            }
            if show_profile:
                profile["effective"] = result.effective_profile
        _json_result(
            result.status,
            {
                "input": str(result.input),
                "sources": [str(path) for path in result.sources],
                "profile": profile,
                "output": str(result.output) if result.output is not None else None,
                "diagnostics": _diagnostics(result.diagnostics),
            },
        )
    else:
        for issue in result.diagnostics:
            prefix = "警告 " if issue.severity == "warning" else ""
            print(f"{prefix}{issue}", file=sys.stderr)
        if result.status == 0:
            print(f"已生成 {result.output}" if result.output is not None else f"校验通过 {result.input}")


def _report_audit(result: AuditResult, output_format: str) -> None:
    if output_format == "json":
        _json_result(
            result.status,
            {
                "input": str(result.input),
                "evidence": result.evidence,
                "diagnostics": _diagnostics(result.diagnostics),
            },
        )
    else:
        for issue in result.diagnostics:
            print(issue, file=sys.stderr)
        if result.evidence is not None:
            fields = "，".join(f"{kind} {count}" for kind, count in result.evidence["fields"].items())
            suffix = f"（{fields}）" if fields else ""
            if not any(issue.severity == "error" for issue in result.diagnostics):
                print(f"DOCX 结构检查通过{suffix}")
            if layout := result.evidence.get("word_layout"):
                print(f"Word 排版检查 {layout['status']} {layout.get('reason', '')}".rstrip())
                for finding in layout["issues"] if layout["status"] in ("passed", "failed") else ():
                    print(json.dumps(finding, ensure_ascii=False), file=sys.stderr)


def main(argv: list[str] | None = None) -> int:
    if os.name == "nt":
        for stream in (sys.stdout, sys.stderr):
            if not stream.isatty() and hasattr(stream, "reconfigure"):
                stream.reconfigure(encoding="utf-8", errors="replace")
    args = _arguments(argv)
    if args.format != "json":
        return _execute(args)
    try:
        return _execute(args)
    except Exception as error:
        # Keep unexpected implementation failures distinct from unreadable inputs.
        path = args.document if args.command in ("audit", "refresh") else args.source
        message = f"{type(error).__name__}: {error}"
        issue = Diagnostic(Location(path), message, "INTERNAL_ERROR")
        payload: dict[str, object] = {"input": str(path), "diagnostics": _diagnostics((issue,))}
        if args.command == "audit":
            payload["evidence"] = None
        elif args.command == "refresh":
            if args.json_version == 1:
                payload["reason"] = message
            else:
                payload.update(output=None, word_refresh={"status": "error", "reason": message})
        else:
            payload.update(output=None, sources=[], profile=None)
        _json_result(1, payload, version=getattr(args, "json_version", 1))
        return 1


def _execute(args: argparse.Namespace) -> int:
    if args.command == "refresh":
        result = refresh_document(args.document, args.output, force=args.force, timeout=args.word_timeout)
        status = 0 if result["status"] == "passed" else 1
        if args.format == "json":
            if args.json_version == 1:
                _emit_json(result["status"], {k: v for k, v in result.items() if k != "status"}, 1)
            else:
                refresh = {key: value for key, value in result.items() if key != "output"}
                _json_result(
                    status,
                    {"input": str(args.document.absolute()), "output": result.get("output"), "word_refresh": refresh},
                    version=2,
                )
        elif result["status"] == "passed":
            print(f"已刷新并保存 {result['output']}")
        else:
            print(f"Word 刷新 {result['status']} {result['reason']}", file=sys.stderr)
        return status
    if args.command == "audit":
        inspection = audit_document(
            args.document,
            source=args.source,
            profile=args.profile,
            word=args.word,
            require_word=args.require_word,
            word_timeout=args.word_timeout,
        )
        _report_audit(inspection, args.format)
        return inspection.status
    built = run(
        args.source, profile=args.profile, output=getattr(args, "output", None), force=getattr(args, "force", False)
    )
    _report(built, args.format, show_profile=args.show_profile)
    return built.status
