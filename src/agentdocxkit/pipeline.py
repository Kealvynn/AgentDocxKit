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
        inputs = {result.input, *result.sources, result.profile, *ready.resources.input_paths}
        if output.resolve() in inputs:
            diagnostic = Diagnostic(location, "Output must differ from input", "OUTPUT_INPUT_CONFLICT")
            return replace(result, diagnostics=(*result.diagnostics, diagnostic), status=2)
        if output.suffix.lower() != ".docx":
            diagnostic = Diagnostic(location, "Output must have a .docx extension", "OUTPUT_TYPE")
            return replace(result, diagnostics=(*result.diagnostics, diagnostic), status=2)
        with atomic_output(output, force=force) as stream:
            render(ready, stream)
    except FileExistsError:
        diagnostic = Diagnostic(location, "File exists. Use --force to replace it.", "OUTPUT_EXISTS")
    except PermissionError as error:
        diagnostic = Diagnostic(
            location,
            f"Cannot write file: {error}",
            "OUTPUT_PERMISSION",
            "Check directory permissions or close the destination file in Word.",
        )
    except (OSError, ValueError, LxmlError, BadZipFile, RuntimeError) as error:
        diagnostic = Diagnostic(location, f"Cannot generate DOCX: {error}", "OUTPUT_FAILED")
    else:
        return replace(result, output=output.absolute())
    return replace(result, diagnostics=(*result.diagnostics, diagnostic), status=1)
