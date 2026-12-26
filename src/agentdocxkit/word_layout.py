"""Optional read-only pagination evidence from desktop Word."""

import json
import os
import shutil
import subprocess
import time
from dataclasses import asdict
from importlib.resources import files
from pathlib import Path
from typing import Literal, NotRequired, TypedDict, cast
from uuid import uuid4

from .output import publish_staged
from .project import LayoutChecks
from .style_names import BODY_HEADING, CODE_TABLE_STYLE, FRONT_ENTRY, REFERENCES_HEADING
from .word_xml import BODY_BOOKMARK, SOURCE_PATTERN

WORD_TIMEOUT = 90
_PROTOCOL = 2


class WordUnavailable(TypedDict):
    status: Literal["error", "skipped"]
    reason: str
    output: NotRequired[str]


class Refreshed(TypedDict):
    status: Literal["passed"]
    pages: int
    reference_fields: int
    toc_page_references: int
    other_page_references: int
    reference_updates: int
    pagination_passes: int
    sequence_fields: int
    tables_of_contents: int
    output: NotRequired[str]


class HeadingEntry(TypedDict):
    title: str
    level: int
    style: str
    toc: bool
    start: int
    number: str | None
    page: int
    display_page: int
    source: NotRequired[str | None]


class TocEntry(TypedDict):
    text: str
    display_page: int


class WordSection(TypedDict):
    title: str
    page: int
    end_page: int
    pages: int


class WordIssue(TypedDict):
    code: str
    severity: NotRequired[Literal["warning", "error"]]
    source: NotRequired[str | None]
    path: NotRequired[str]
    line: NotRequired[int]
    page: NotRequired[int]
    display_page: NotRequired[int]
    heading: NotRequired[str]
    expected: NotRequired[int]
    actual: NotRequired[int]


class WordLayout(TypedDict):
    status: Literal["passed", "failed"]
    pages: int
    section_start_pages: list[int]
    body_start_page: int
    paragraphs_checked: int
    tables_checked: int
    captions_checked: int
    headings: list[HeadingEntry]
    front_headings: list[HeadingEntry]
    sections: list[WordSection]
    toc_entries: list[TocEntry]
    issues: list[WordIssue]


LayoutResult = WordLayout | WordUnavailable
RefreshResult = Refreshed | WordUnavailable


def inspect_layout(
    path: Path, checks: LayoutChecks, *, front_matter: bool, page_numbers: bool = False, timeout: float = WORD_TIMEOUT
) -> LayoutResult:
    settings = {
        "operation": "audit",
        "front_matter": front_matter,
        "page_numbers": page_numbers,
        "body_bookmark": BODY_BOOKMARK,
        "source_pattern": SOURCE_PATTERN,
        "code_table_style": CODE_TABLE_STYLE,
        "body_heading_pattern": rf"^{BODY_HEADING} (\d)$",
        "front_entry_pattern": rf"^{FRONT_ENTRY} (\d)$",
        "references_heading": REFERENCES_HEADING,
        **asdict(checks),
    }
    return cast(LayoutResult, _run_word(path, settings, timeout=timeout))


def refresh_document(path: Path, output: Path, *, force: bool = False, timeout: float = WORD_TIMEOUT) -> RefreshResult:
    try:
        path, output = path.resolve(), output.absolute()
        if path.suffix.lower() != ".docx" or output.suffix.lower() != ".docx" or path == output.resolve():
            return {"status": "error", "reason": "refresh 需要两个不同的 .docx 路径"}
    except (OSError, RuntimeError, ValueError) as error:
        return {"status": "error", "reason": str(error)}
    directory = output.parent / f".adk-refresh-{uuid4().hex}"
    created = False
    cleanup = None
    try:
        if output.exists() and not force:
            raise FileExistsError(f"输出副本已存在：{output}。使用 --force 替换。")
        # Windows mkdtemp may retry access-denied errors as name collisions.
        directory.mkdir(mode=0o700)
        created = True
        staged = directory / "report.docx"
        shutil.copyfile(path, staged)
        result = cast(RefreshResult, _run_word(staged, {"operation": "refresh"}, timeout=timeout))
        if result["status"] == "passed":
            publish_staged(staged, output, force=force)
            result["output"] = str(output)
    except (OSError, ValueError) as error:
        result = {"status": "error", "reason": str(error)}
    finally:
        if created:
            try:
                shutil.rmtree(directory)
            except OSError as error:
                cleanup = f"暂存目录未清理 {directory}：{error}"
    if cleanup:
        if result["status"] == "passed":
            return cast(WordUnavailable, {**result, "status": "error", "reason": cleanup})
        result["reason"] = f"{result['reason']} {cleanup}"
    return result


def _powershell():
    if os.name != "nt":
        return None
    import ctypes

    buffer = ctypes.create_unicode_buffer(32768)
    length = ctypes.windll.kernel32.GetSystemDirectoryW(buffer, len(buffer))
    if not 0 < length < len(buffer):
        return None
    path = Path(buffer.value) / "WindowsPowerShell" / "v1.0" / "powershell.exe"
    return str(path) if path.is_file() else None


def _word_response(raw: str, operation: str) -> dict:
    """Validate the private Word wire format before using or publishing results."""
    data = json.loads(raw)
    if not isinstance(data, dict) or type(data.get("protocol")) is not int or data["protocol"] != _PROTOCOL:
        raise ValueError("Word 响应协议版本缺失或不匹配")
    if data.get("operation") != operation or operation not in ("audit", "refresh"):
        raise ValueError("Word 响应操作不匹配")
    del data["protocol"], data["operation"]

    def require(record, **fields):
        for key, kind in fields.items():
            if not isinstance(record, dict) or type(record.get(key)) is not kind:
                raise ValueError(f"Word 响应字段缺失或类型错误：{key}")
            if kind is int and record[key] < 0:
                raise ValueError(f"Word 响应数值无效：{key}")

    status = data.get("status")
    if status in ("error", "skipped"):
        require(data, reason=str)
        if not data["reason"].strip():
            raise ValueError("Word 未提供失败原因")
        return data
    if status != "passed" and not (operation == "audit" and status == "failed"):
        raise ValueError("Word 响应状态无效")
    require(data, pages=int)
    if not data["pages"]:
        raise ValueError("Word 总页数无效")
    if operation == "refresh":
        require(
            data,
            reference_fields=int,
            sequence_fields=int,
            tables_of_contents=int,
            toc_page_references=int,
            other_page_references=int,
            reference_updates=int,
            pagination_passes=int,
        )
        if not 2 <= data["pagination_passes"] <= 4:
            raise ValueError("Word 分页稳定轮数无效")
        return data

    require(
        data,
        section_start_pages=list,
        body_start_page=int,
        paragraphs_checked=int,
        tables_checked=int,
        captions_checked=int,
        headings=list,
        front_headings=list,
        sections=list,
        toc_entries=list,
        issues=list,
    )
    starts = data["section_start_pages"]
    if (
        not starts
        or starts[0] != 1
        or any(type(page) is not int or not 1 <= page <= data["pages"] for page in starts)
        or starts != sorted(starts)
    ):
        raise ValueError("Word 节起始物理页无效")
    if not 1 <= data["body_start_page"] <= data["pages"]:
        raise ValueError("Word 正文起始页无效")
    for heading in data["headings"] + data["front_headings"]:
        require(heading, title=str, level=int, style=str, toc=bool, start=int, page=int, display_page=int)
        if not isinstance(heading.get("source"), (str, type(None))):
            raise ValueError("Word 标题来源无效")
        if "number" not in heading or not isinstance(heading["number"], (str, type(None))):
            raise ValueError("Word 标题编号无效")
    for entry in data["toc_entries"]:
        require(entry, text=str, display_page=int)
    for section in data["sections"]:
        require(section, title=str, page=int, end_page=int, pages=int)
    for issue in data["issues"]:
        require(issue, code=str)
        if not issue["code"] or issue.get("severity", "error") not in ("warning", "error"):
            raise ValueError("Word 诊断无效")
        if not isinstance(issue.get("source"), (str, type(None))):
            raise ValueError("Word 诊断来源无效")
    if (status == "failed") != any(i.get("severity") != "warning" for i in data["issues"]):
        raise ValueError("Word 状态与诊断不一致")
    return data


def _run_word(path: Path, settings: dict, *, timeout: float) -> dict:
    powershell = _powershell()
    if powershell is None:
        return {"status": "skipped", "reason": "桌面 Word 排版检查需要 Windows PowerShell 和 Word"}
    script = files("agentdocxkit").joinpath("word_layout.ps1").read_text(encoding="utf-8")
    # Check the deadline between COM calls. Allow Close/Quit to run before the hard stop.
    deadline = int((time.time() + timeout) * 1000)
    payload = json.dumps(
        {"protocol": _PROTOCOL, "path": str(path.resolve()), "deadline": deadline, "timeout": timeout, **settings}
    )
    try:
        result = subprocess.run(
            [powershell, "-NoProfile", "-NonInteractive", "-Command", script],
            env={**os.environ, "AGENTDOCXKIT_WORD_LAYOUT": payload},
            capture_output=True,
            encoding="utf-8",
            errors="replace",
            timeout=timeout + 5,
            check=False,
        )
        if result.returncode != 0:
            return {"status": "error", "reason": result.stderr.strip() or "Word 检查进程退出"}
        return _word_response(result.stdout, settings["operation"])
    except subprocess.TimeoutExpired:
        return {
            "status": "error",
            "reason": f"Word 操作超过 {timeout:g} 秒。关闭超时，可能残留 Word 实例。请检查弹窗、临时目录和文件占用。",
        }
    except (OSError, ValueError) as error:
        return {"status": "error", "reason": str(error)}
