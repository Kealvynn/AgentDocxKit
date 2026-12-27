"""Stable document identifiers and format limits."""

from hashlib import sha256
from os.path import relpath
from pathlib import Path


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


def chapter_bookmark(entry: Path, source: Path) -> str:
    try:
        identity = Path(relpath(source, entry.parent)).as_posix()
    except ValueError:  # A Windows project can refer to a source on another drive.
        identity = source.as_posix()
    return "_ADKC" + sha256(identity.encode("utf-8")).hexdigest()[:32]
