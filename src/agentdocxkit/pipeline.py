"""Prepare one document for checking or rendering, then publish it atomically."""

import json
import os
from dataclasses import asdict, dataclass, replace
from hashlib import sha256
from pathlib import Path
from uuid import uuid4
from zipfile import BadZipFile

from lxml.etree import LxmlError

from .diagnostics import Diagnostic, InputError, Location
from .model import Heading
from .profiles import load_profile
from .project import load_manuscript, load_project
from .render import render
from .validate import ReadyDocument, validate


@dataclass(frozen=True)
class Result:
    input: Path
    sources: tuple[Path, ...] = ()
    profile: Path | None = None
    profile_fingerprint: str | None = None
    effective_profile: dict | None = None
    output: Path | None = None
    diagnostics: tuple[Diagnostic, ...] = ()
    status: int = 0


def _write(ready: ReadyDocument, output: Path, *, force: bool) -> None:
    if not force and output.exists():
        raise FileExistsError(output)
    # On Windows tempfile retries permission failures as collisions. Create once, exclusively.
    staged = output.parent / f".adk-{uuid4().hex}.tmp"
    stream = open(staged, "xb", opener=lambda path, flags: os.open(path, flags, 0o600))
    try:
        with stream:
            render(ready, stream)
        publish_staged(staged, output, force=force)
    finally:
        staged.unlink(missing_ok=True)


def publish_staged(staged: Path, output: Path, *, force: bool) -> None:
    if force:
        staged.replace(output)
    elif os.name == "nt":
        staged.rename(output)  # Windows rename fails if the destination exists.
    else:
        os.link(staged, output)


def prepare(entry: Path, *, profile: Path | None = None) -> tuple[Result, ReadyDocument | None]:
    result = Result(entry.absolute())
    try:
        project = load_project(entry)
        profile_path = profile.resolve() if profile is not None else project.profile
        result = Result(project.entry, project.sources, profile_path)
        manuscript, parse_errors, read_status = load_manuscript(project)
        chapter_count = sum(
            isinstance(block, Heading) and block.level == 1 and block.toc is not False
            for chapter in manuscript.body_chapters
            for block in chapter.blocks
        )
        layout = load_profile(profile_path, chapter_count=chapter_count)
        effective_profile = asdict(layout)
        canonical_profile = json.dumps(effective_profile, sort_keys=True).encode("utf-8")
        result = replace(
            result, effective_profile=effective_profile, profile_fingerprint=sha256(canonical_profile).hexdigest()
        )
    except InputError as error:
        return replace(result, diagnostics=(error.diagnostic,), status=error.status), None
    except (OSError, RuntimeError, ValueError) as error:
        return replace(
            result,
            diagnostics=(Diagnostic(Location(entry), f"无法准备输入：{error}", "INPUT_PREPARATION_FAILED"),),
            status=1,
        ), None

    complete = not any(issue.severity == "error" for issue in parse_errors)
    ready, validation_errors = validate(manuscript, layout, project=project, complete=complete)
    order = {path: index for index, path in enumerate(project.sources)}
    diagnostics = sorted(
        parse_errors + validation_errors,
        key=lambda error: (order.get(error.location.path, -1), error.location.line or 0),
    )
    result = replace(result, diagnostics=tuple(diagnostics))
    if any(issue.severity == "error" for issue in diagnostics):
        return replace(result, status=read_status or 2), None
    assert result.profile_fingerprint is not None
    return result, replace(ready, profile_fingerprint=result.profile_fingerprint)


def run(entry: Path, *, profile: Path | None = None, output: Path | None = None, force: bool = False) -> Result:
    result, ready = prepare(entry, profile=profile)
    if output is None or ready is None:
        return result

    location = Location(output.absolute())
    try:
        if output.resolve() in {result.input, *result.sources, result.profile}:
            diagnostic = Diagnostic(location, "输出文件须与输入不同", "OUTPUT_INPUT_CONFLICT")
            return replace(result, diagnostics=(*result.diagnostics, diagnostic), status=2)
        if output.suffix.lower() != ".docx":
            diagnostic = Diagnostic(location, "输出文件须使用 .docx 扩展名", "OUTPUT_TYPE")
            return replace(result, diagnostics=(*result.diagnostics, diagnostic), status=2)
        _write(ready, output, force=force)
    except FileExistsError:
        diagnostic = Diagnostic(location, "文件已存在，需要 --force 才能替换", "OUTPUT_EXISTS")
    except PermissionError as error:
        diagnostic = Diagnostic(
            location, f"无法写入文件：{error}", "OUTPUT_PERMISSION", "检查目录权限，或关闭 Word 中打开的目标文件。"
        )
    except (OSError, ValueError, LxmlError, BadZipFile, RuntimeError) as error:
        diagnostic = Diagnostic(location, f"生成 DOCX 失败：{error}", "OUTPUT_FAILED")
    else:
        return replace(result, output=output.absolute())
    return replace(result, diagnostics=(*result.diagnostics, diagnostic), status=1)
