"""Locations and diagnostics shared by the command and document pipeline."""

import re
import tomllib
from dataclasses import dataclass
from pathlib import Path


@dataclass(frozen=True)
class Location:
    path: Path
    line: int | None = None

    def __str__(self) -> str:
        return str(self.path) if self.line is None else f"{self.path}:{self.line}"


@dataclass(frozen=True)
class Diagnostic:
    location: Location
    message: str
    code: str
    hint: str | None = None
    severity: str = "error"

    def __str__(self) -> str:
        message = f"{self.location}: {self.message}"
        return f"{message} ({self.hint})" if self.hint else message


class InputError(ValueError):
    def __init__(self, diagnostic: Diagnostic, status: int = 2):
        super().__init__(str(diagnostic))
        self.diagnostic = diagnostic
        self.status = status


def toml_error_line(error: tomllib.TOMLDecodeError, text: str) -> int:
    line = getattr(error, "lineno", None)
    if line is not None:
        return line
    match = re.search(r"\(at line (\d+)", str(error))
    return int(match[1]) if match else len(text.splitlines()) or 1
