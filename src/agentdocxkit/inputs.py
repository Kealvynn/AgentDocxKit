"""Shared text rules and file diagnostics for manuscript inputs."""

import re
import tomllib
from pathlib import Path

from agentdocxkit.diagnostics import Diagnostic, InputError, Location, toml_error_line

URI_SCHEME = re.compile(r"^[a-z][a-z0-9+.-]*:", re.IGNORECASE)
INVALID_XML = re.compile(r"[\x00-\x08\x0b\x0c\x0e-\x1f\ufffe\uffff]")


def one_line(value: object) -> bool:
    return isinstance(value, str) and not INVALID_XML.search(value) and not any(c in value for c in "\r\n\t")


def read_text(path: Path, *, profile: bool = False) -> str:
    try:
        return path.read_text(encoding="utf-8-sig")
    except UnicodeDecodeError as error:
        if profile:
            raise InputError(Diagnostic(Location(path), "版式文件须使用 UTF-8", "PROFILE_ENCODING")) from error
        raise InputError(
            Diagnostic(Location(path), f"文件须使用 UTF-8，第 {error.start + 1} 字节附近有无效编码", "INPUT_ENCODING")
        ) from error
    except OSError as error:
        label, code = ("版式", "PROFILE_READ_FAILED") if profile else ("输入", "INPUT_READ_FAILED")
        raise InputError(Diagnostic(Location(path), f"无法读取{label}：{error.strerror or error}", code), 1) from error


def parse_toml(path: Path, text: str, *, profile: bool = False) -> dict:
    label, code = ("版式", "PROFILE_TOML_INVALID") if profile else ("项目", "PROJECT_TOML_INVALID")
    try:
        return tomllib.loads(text)
    except tomllib.TOMLDecodeError as error:
        raise InputError(
            Diagnostic(Location(path, toml_error_line(error, text)), f"无效的{label} TOML：{error}", code)
        ) from error
    except (RecursionError, ValueError) as error:
        raise InputError(Diagnostic(Location(path), f"无效的{label} TOML：{error}", code)) from error
