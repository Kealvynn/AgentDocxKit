"""Prepare one document for checking or rendering, then publish it atomically."""

import json
from dataclasses import asdict, replace
from hashlib import sha256
from pathlib import Path
from zipfile import BadZipFile

from lxml.etree import LxmlError

from .diagnostics import Diagnostic, InputError, Location
from .model import Heading
from .output import atomic_output
from .profiles import load_profile
from .project import DocxCover, load_manuscript, load_project
from .render import render
from .results import Result
from .validate import ReadyDocument, validate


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
        result = replace(result, effective_profile=effective_profile)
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
    external = ready.resources.cover_docx
    if external is not None or not isinstance(project.cover, DocxCover):
        payload = {"profile": effective_profile, "cover_sha256": external.digest} if external else effective_profile
        canonical = json.dumps(payload, sort_keys=True).encode("utf-8")
        result = replace(result, profile_fingerprint=sha256(canonical).hexdigest())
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
        inputs = {result.input, *result.sources, result.profile}
        external = ready.resources.cover_docx
        if external:
            inputs.add(external.path)
        if output.resolve() in inputs:
            diagnostic = Diagnostic(location, "输出文件须与输入不同", "OUTPUT_INPUT_CONFLICT")
            return replace(result, diagnostics=(*result.diagnostics, diagnostic), status=2)
        if output.suffix.lower() != ".docx":
            diagnostic = Diagnostic(location, "输出文件须使用 .docx 扩展名", "OUTPUT_TYPE")
            return replace(result, diagnostics=(*result.diagnostics, diagnostic), status=2)
        if external:
            return replace(result, diagnostics=(*result.diagnostics, external.pending()), status=2)
        with atomic_output(output, force=force) as stream:
            render(ready, stream)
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
