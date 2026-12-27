"""Prepare one document for checking or rendering, then publish it atomically."""

from dataclasses import replace
from pathlib import Path
from zipfile import BadZipFile

from lxml.etree import LxmlError

from agentdocxkit.diagnostics import Diagnostic, Location
from agentdocxkit.output import atomic_output
from agentdocxkit.preparation.document import prepare
from agentdocxkit.rendering.document import render
from agentdocxkit.results import Result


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
