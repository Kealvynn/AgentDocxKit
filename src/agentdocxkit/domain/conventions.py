"""Stable document identifiers and format limits."""

import re
from hashlib import sha256
from os.path import relpath
from pathlib import Path

from agentdocxkit.diagnostics import Location


def bookmark_name(key: str) -> str:
    return "_ADK" + sha256(key.encode("utf-8")).hexdigest()[:32]


def source_bookmark(source: int, line: int, kind: str) -> str:
    return f"_ADKS{source}_{line}_{kind}"


# Desktop Word refuses rows with more cells, even in schema-valid packages.
MAX_TABLE_CELLS = 63

PROFILE_PREFIX = "urn:agentdocxkit:profile:sha256:"
TOC_PLACEHOLDER = "…"
BODY_BOOKMARK = "_ADKBodyStart"
SOURCE_PATTERN = r"^_ADKS(\d+)_(\d+)_[chfpt]$"


def source_location(name: str | None, sources: tuple[Path, ...]) -> Location | None:
    # Word bookmark names are case-insensitive and at most 40 characters long.
    if name and len(name) <= 40 and (match := re.fullmatch(SOURCE_PATTERN, name, re.IGNORECASE)):
        index, line = map(int, match.groups())
        if index < len(sources) and line:
            return Location(sources[index], line)
    return None


def chapter_bookmark(entry: Path, source: Path) -> str:
    try:
        identity = Path(relpath(source, entry.parent)).as_posix()
    except ValueError:  # A Windows project can refer to a source on another drive.
        identity = source.as_posix()
    return "_ADKC" + sha256(identity.encode("utf-8")).hexdigest()[:32]
