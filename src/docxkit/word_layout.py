"""Optional read-only pagination evidence from desktop Word."""

from dataclasses import asdict
from importlib.resources import files
import json
import os
from pathlib import Path
import shutil
import subprocess
from uuid import uuid4

from .pipeline import publish_staged
from .project import LayoutChecks
from .word_styles import BODY_HEADING, CODE_TABLE_STYLE, FRONT_ENTRY, REFERENCES_HEADING
from .word_xml import BODY_BOOKMARK, SOURCE_PATTERN


WORD_TIMEOUT = 90


def inspect_layout(path: Path, checks: LayoutChecks, *, front_matter: bool, timeout: float = WORD_TIMEOUT) -> dict:
    settings = {
        "operation": "audit", "front_matter": front_matter, "body_bookmark": BODY_BOOKMARK,
        "source_pattern": SOURCE_PATTERN, "code_table_style": CODE_TABLE_STYLE,
        "body_heading_pattern": rf"^{BODY_HEADING} (\d)$", "front_entry_pattern": rf"^{FRONT_ENTRY} (\d)$",
        "references_heading": REFERENCES_HEADING, **asdict(checks),
    }
    return _run_word(path, settings, timeout=timeout)


def refresh_document(path: Path, output: Path, *, force: bool = False, timeout: float = WORD_TIMEOUT) -> dict:
    path, output = path.resolve(), output.absolute()
    if path.suffix.lower() != ".docx" or output.suffix.lower() != ".docx" or path == output.resolve():
        return {"status": "error", "reason": "refresh 需要两个不同的 .docx 路径"}
    try:
        if output.exists() and not force:
            raise FileExistsError(f"输出副本已存在：{output}。使用 --force 替换。")
        # Windows mkdtemp may retry access-denied errors as name collisions.
        directory = output.parent / f".adk-refresh-{uuid4().hex}"
        directory.mkdir(mode=0o700)
        try:
            staged = directory / "report.docx"
            shutil.copyfile(path, staged)
            result = _run_word(staged, {"operation": "refresh"}, timeout=timeout)
            if result["status"] == "passed":
                publish_staged(staged, output, force=force)
                result["output"] = str(output)
            return result
        finally:
            shutil.rmtree(directory)
    except (OSError, ValueError) as error:
        return {"status": "error", "reason": str(error)}


def _run_word(path: Path, settings: dict, *, timeout: float) -> dict:
    powershell = shutil.which("powershell.exe") if os.name == "nt" else None
    if powershell is None:
        return {"status": "skipped", "reason": "桌面 Word 排版检查需要 Windows PowerShell 和 Word"}
    script = files("docxkit").joinpath("word_layout.ps1").read_text(encoding="utf-8")
    payload = json.dumps({"path": str(path.resolve()), **settings})
    try:
        result = subprocess.run(
            [powershell, "-NoProfile", "-NonInteractive", "-Command", script],
            env={**os.environ, "AGENTDOCKIT_WORD_LAYOUT": payload},
            capture_output=True, encoding="utf-8", errors="replace", timeout=timeout, check=False,
        )
        if result.returncode != 0:
            return {"status": "error", "reason": result.stderr.strip() or "Word 检查进程退出"}
        return json.loads(result.stdout)
    except subprocess.TimeoutExpired:
        return {"status": "error", "reason": f"Word 操作超过 {timeout:g} 秒。请检查 Word 弹窗、临时目录和文件占用。"}
    except (OSError, ValueError) as error:
        return {"status": "error", "reason": str(error)}
