"""Read-only pagination and staged refresh through desktop Word."""

import json
import os
import shutil
import subprocess
import time
from dataclasses import asdict
from importlib.resources import files
from math import isfinite
from pathlib import Path
from typing import cast
from uuid import uuid4

from agentdocxkit.domain.conventions import BODY_BOOKMARK, SOURCE_PATTERN
from agentdocxkit.domain.project import LayoutChecks
from agentdocxkit.ooxml.style_names import BODY_HEADING, CODE_TABLE_STYLE, FRONT_ENTRY, REFERENCES_HEADING
from agentdocxkit.output import publish_staged
from agentdocxkit.word.protocol import PROTOCOL, LayoutResult, RefreshResult, WordUnavailable, parse_response

WORD_TIMEOUT = 90


def validate_timeout(seconds: float) -> None:
    if not isfinite(seconds) or not 0 < seconds <= 86400:
        raise ValueError("Word timeout must be positive and at most 86400 seconds")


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
        **{k: v for k, v in asdict(checks).items() if k not in ("min_pages", "max_pages")},
    }
    return cast(LayoutResult, _run_word(path, settings, timeout=timeout))


def refresh_document(path: Path, output: Path, *, force: bool = False, timeout: float = WORD_TIMEOUT) -> RefreshResult:
    try:
        path, output = path.resolve(), output.absolute()
        if path.suffix.lower() != ".docx" or output.suffix.lower() != ".docx" or path == output.resolve():
            return {"status": "error", "reason": "refresh requires two distinct .docx paths"}
    except (OSError, RuntimeError, ValueError) as error:
        return {"status": "error", "reason": str(error)}
    directory = output.parent / f".adk-refresh-{uuid4().hex}"
    created = False
    cleanup = None
    try:
        if output.exists() and not force:
            raise FileExistsError(f"Output copy exists: {output}. Use --force to replace it.")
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
                cleanup = f"Cannot remove staging directory {directory}: {error}"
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


def _run_word(path: Path, settings: dict, *, timeout: float) -> dict:
    try:
        validate_timeout(timeout)
    except ValueError as error:
        return {"status": "error", "reason": str(error)}
    powershell = _powershell()
    if powershell is None:
        return {"status": "skipped", "reason": "Desktop layout checks require Windows PowerShell and Word"}
    try:
        script = files("agentdocxkit.word").joinpath("desktop.ps1").read_text(encoding="utf-8")
        # Check the deadline between COM calls. Allow Close/Quit to run before the hard stop.
        deadline = int((time.time() + timeout) * 1000)
        payload = json.dumps(
            {"protocol": PROTOCOL, "path": str(path.resolve()), "deadline": deadline, "timeout": timeout, **settings}
        )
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
            return {"status": "error", "reason": result.stderr.strip() or "Word check process exited"}
        return parse_response(result.stdout, settings["operation"])
    except subprocess.TimeoutExpired:
        return {
            "status": "error",
            "reason": f"Word operation exceeded {timeout:g} seconds. Shutdown timed out and Word may still be running. Check dialogs, temporary files and file locks.",
        }
    except (OSError, ValueError) as error:
        return {"status": "error", "reason": str(error)}
