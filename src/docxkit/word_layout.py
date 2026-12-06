"""Optional read-only pagination evidence from desktop Word."""

from dataclasses import asdict
from importlib.resources import files
import json
import os
from pathlib import Path
import shutil
import subprocess
from tempfile import TemporaryDirectory

from .pipeline import publish_staged
from .project import LayoutChecks


def inspect_layout(path: Path, checks: LayoutChecks, *, front_matter: bool) -> dict:
    return _run_word(path, {"operation": "audit", "front_matter": front_matter, **asdict(checks)})


def refresh_document(path: Path, output: Path, *, force: bool = False) -> dict:
    path, output = path.resolve(), output.absolute()
    if path.suffix.lower() != ".docx" or output.suffix.lower() != ".docx" or path == output.resolve():
        return {"status": "error", "reason": "refresh 需要两个不同的 .docx 路径"}
    try:
        if output.exists() and not force:
            raise FileExistsError(f"输出副本已存在：{output}。使用 --force 替换。")
        with TemporaryDirectory(dir=output.parent, prefix=".adk-refresh-") as directory:
            staged = Path(directory) / "report.docx"
            shutil.copyfile(path, staged)
            result = _run_word(staged, {"operation": "refresh"})
            if result["status"] == "passed":
                publish_staged(staged, output, force=force)
                result["output"] = str(output)
            return result
    except (OSError, ValueError) as error:
        return {"status": "error", "reason": str(error)}


def _run_word(path: Path, settings: dict) -> dict:
    powershell = shutil.which("powershell.exe") if os.name == "nt" else None
    if powershell is None:
        return {"status": "skipped", "reason": "桌面 Word 排版检查需要 Windows PowerShell 和 Word"}
    script = files("docxkit").joinpath("word_layout.ps1").read_text(encoding="utf-8")
    payload = json.dumps({"path": str(path.resolve()), **settings})
    try:
        result = subprocess.run(
            [powershell, "-NoProfile", "-NonInteractive", "-Command", script],
            env={**os.environ, "AGENTDOCKIT_WORD_LAYOUT": payload},
            capture_output=True, encoding="utf-8", errors="replace", timeout=90, check=False,
        )
        if result.returncode != 0:
            return {"status": "error", "reason": result.stderr.strip() or "Word 检查进程退出"}
        return json.loads(result.stdout)
    except (OSError, ValueError, subprocess.TimeoutExpired) as error:
        return {"status": "error", "reason": str(error)}
