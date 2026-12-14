"""Read and validate local images once per document preparation."""

import re
import warnings
from io import BytesIO
from pathlib import Path
from struct import error as StructError

from docx.image.exceptions import InvalidImageStreamError, UnexpectedEndOfFileError, UnrecognizedImageError
from docx.image.image import Image
from PIL import Image as RasterImage
from PIL import ImageSequence

from .diagnostics import Diagnostic, Location
from .inputs import URI_SCHEME

_WINDOWS_DRIVE = re.compile(r"^[a-z]:[/\\]", re.IGNORECASE)


class ImageCache:
    def __init__(self):
        self._results: dict[Path, bytes | tuple[str, str]] = {}

    def load(self, location: Location, name: str) -> tuple[bytes | None, Diagnostic | None]:
        if URI_SCHEME.match(name) and not _WINDOWS_DRIVE.match(name):
            return None, Diagnostic(location, "图片须使用本地文件路径", "IMAGE_INVALID")
        try:
            path = (location.path.parent / name).resolve()
        except (OSError, RuntimeError, ValueError) as error:
            return None, Diagnostic(location, f"无法解析图片路径 {name}：{error}", "IMAGE_READ_FAILED")
        if path not in self._results:
            self._results[path] = _read_image(path)
        result = self._results[path]
        if isinstance(result, bytes):
            return result, None
        code, message = result
        return None, Diagnostic(location, message, code, "检查相对于声明文件的位置及图片格式。")


def _read_image(path: Path) -> bytes | tuple[str, str]:
    try:
        data = path.read_bytes()
    except (OSError, ValueError) as error:
        return "IMAGE_READ_FAILED", f"无法读取图片 {path}：{error}"
    if not valid_image(data):
        return "IMAGE_INVALID", f"图片损坏或格式不受支持：{path}"
    return data


def valid_image(data: bytes) -> bool:
    try:
        image = Image.from_blob(data)
        if min(image.px_width, image.px_height, image.horz_dpi, image.vert_dpi) <= 0:
            raise InvalidImageStreamError
        with warnings.catch_warnings():
            warnings.simplefilter("error", RasterImage.DecompressionBombWarning)
            with RasterImage.open(BytesIO(data)) as raster:
                for frame in ImageSequence.Iterator(raster):
                    frame.load()
    except (
        InvalidImageStreamError,
        UnexpectedEndOfFileError,
        UnrecognizedImageError,
        RasterImage.DecompressionBombError,
        RasterImage.DecompressionBombWarning,
        StructError,
        SyntaxError,
        UnicodeError,
        IndexError,
        OSError,
        ValueError,
    ):
        return False
    return True
