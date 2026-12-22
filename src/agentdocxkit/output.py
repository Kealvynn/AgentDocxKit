"""Publish completed files without exposing partial writes or clobbering concurrent outputs."""

import os
from collections.abc import Iterator
from contextlib import contextmanager
from pathlib import Path
from typing import BinaryIO
from uuid import uuid4


@contextmanager
def atomic_output(output: Path, *, force: bool) -> Iterator[BinaryIO]:
    if not force and output.exists():
        raise FileExistsError(output)
    # On Windows tempfile retries permission failures as collisions. Create once, exclusively.
    staged = output.parent / f".adk-{uuid4().hex}.tmp"
    stream = open(staged, "xb", opener=lambda path, flags: os.open(path, flags, 0o600))
    try:
        with stream:
            yield stream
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
