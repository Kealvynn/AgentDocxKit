"""CLI output formatting. JSON v2 for refresh, v1 for the other commands."""

import json
import sys

from . import __version__
from .diagnostics import Diagnostic
from .results import AuditResult, Outcome, RefreshOutcome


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


def json_result(result: Outcome, *, show_profile: bool = False) -> dict[str, object]:
    data: dict[str, object] = {
        "schema_version": 2 if isinstance(result, RefreshOutcome) else 1,
        "tool_version": __version__,
        "status": "error" if result.status else "ok",
        "input": str(result.input),
    }
    if not isinstance(result, RefreshOutcome) or result.diagnostics:
        data["diagnostics"] = _diagnostics(result.diagnostics)
    if isinstance(result, RefreshOutcome):
        data["output"] = result.refresh.get("output")
        data["word_refresh"] = {key: value for key, value in result.refresh.items() if key != "output"}
    elif isinstance(result, AuditResult):
        data["evidence"] = result.evidence
    else:
        profile: dict[str, object] | None = None
        if result.profile_fingerprint is not None or result.profile is not None:
            profile = {
                "path": str(result.profile) if result.profile is not None else None,
                "fingerprint": result.profile_fingerprint,
            }
            if show_profile:
                profile["effective"] = result.effective_profile
        data["sources"] = [str(path) for path in result.sources]
        data["profile"] = profile
        data["output"] = str(result.output) if result.output is not None else None
    return data


def report_text(result: Outcome) -> None:
    for issue in result.diagnostics:
        prefix = "警告 " if issue.severity == "warning" else ""
        print(f"{prefix}{issue}", file=sys.stderr)
    if isinstance(result, RefreshOutcome):
        refresh = result.refresh
        if refresh["status"] == "passed":
            print(f"已刷新并保存 {refresh['output']}")
        elif not result.diagnostics:
            print(f"Word 刷新 {refresh['status']} {refresh['reason']}", file=sys.stderr)
    elif isinstance(result, AuditResult):
        if result.evidence is not None:
            fields = "，".join(f"{kind} {count}" for kind, count in result.evidence["fields"].items())
            suffix = f"（{fields}）" if fields else ""
            if result.evidence["structure_status"] == "passed":
                print(f"DOCX 结构检查通过{suffix}")
            if not result.evidence["source_checked"]:
                print("未指定 --source，仅检查成品结构，未比对源稿、版式指纹或外部封面内容")
            if layout := result.evidence.get("word_layout"):
                print(f"Word 排版检查 {layout['status']} {layout.get('reason', '')}".rstrip())
                for finding in layout["issues"] if layout["status"] in ("passed", "failed") else ():
                    print(json.dumps(finding, ensure_ascii=False), file=sys.stderr)
    else:
        if result.status == 0:
            print(f"已生成 {result.output}" if result.output is not None else f"校验通过 {result.input}")
