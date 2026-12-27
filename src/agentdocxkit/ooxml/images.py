"""Read and validate local images once per document preparation."""

import re
import warnings
from dataclasses import dataclass
from io import BytesIO
from pathlib import Path
from struct import error as StructError

from docx.image.exceptions import InvalidImageStreamError, UnexpectedEndOfFileError, UnrecognizedImageError
from docx.image.image import Image
from docx.oxml.shape import CT_Inline
from docx.shape import InlineShape
from docx.shared import Cm, Length
from PIL import Image as RasterImage
from PIL import ImageSequence

from agentdocxkit.diagnostics import Diagnostic, Location
from agentdocxkit.inputs import URI_SCHEME

_WINDOWS_DRIVE = re.compile(r"^[a-z]:[/\\]", re.IGNORECASE)


@dataclass(frozen=True)
class PreparedImage:
    data: bytes
    width: Length
    height: Length

    def insert(self, run, *, drawing_id: int | None = None):
        if drawing_id is None:
            return run.add_picture(BytesIO(self.data), width=self.width, height=self.height)
        # Same relationship and XML creation as Run.add_picture, without rescanning the full story.
        rel, image = run.part.get_or_add_image(BytesIO(self.data))
        inline = CT_Inline.new_pic_inline(drawing_id, rel, image.filename, self.width, self.height)
        run._r.add_drawing(inline)
        return InlineShape(inline)


class ImageCache:
    def __init__(self):
        self._results: dict[Path, Image | tuple[str, str]] = {}

    def load(
        self, location: Location, name: str, width_cm: float, size_location: Location | None = None
    ) -> tuple[PreparedImage | None, Diagnostic | None]:
        if URI_SCHEME.match(name) and not _WINDOWS_DRIVE.match(name):
            return None, Diagnostic(location, "图片须使用本地文件路径", "IMAGE_INVALID")
        try:
            path = (location.path.parent / name).resolve()
        except (OSError, RuntimeError, ValueError) as error:
            return None, Diagnostic(location, f"无法解析图片路径 {name}：{error}", "IMAGE_READ_FAILED")
        if path not in self._results:
            self._results[path] = _read_image(path)
        result = self._results[path]
        if isinstance(result, Image):
            width, height = result.scaled_dimensions(width=Cm(width_cm))
            if min(width, height) < 1:
                return None, Diagnostic(
                    size_location or location,
                    f"图片 {name} 缩放后尺寸为 {width} × {height} EMU，宽高均须大于零",
                    "IMAGE_SIZE_INVALID",
                )
            return PreparedImage(result.blob, width, height), None
        code, message = result
        return None, Diagnostic(location, message, code, "检查相对于声明文件的位置及图片格式。")


def unsupported_vector(data: bytes) -> bool:
    return (
        data[40:44] == b" EMF"
        and data[:4] == bytes([1, 0, 0, 0])
        or data.startswith((bytes.fromhex("d7cdc69a"), bytes.fromhex("01000900"), bytes.fromhex("02000900")))
    )


def _read_image(path: Path) -> Image | tuple[str, str]:
    try:
        data = path.read_bytes()
    except (OSError, ValueError) as error:
        return "IMAGE_READ_FAILED", f"无法读取图片 {path}：{error}"
    if unsupported_vector(data):
        return "IMAGE_UNVERIFIED", f"不支持验证 EMF/WMF，请转换为 PNG：{path}"
    image = decode_image(data)
    if image is None:
        return "IMAGE_INVALID", f"图片损坏或格式不受支持：{path}"
    return image


def decode_image(data: bytes) -> Image | None:
    try:
        image = Image.from_blob(data)
        if (
            min(image.px_width, image.px_height, image.horz_dpi, image.vert_dpi) <= 0
            or min(image.width, image.height) <= 0
        ):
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
        return None
    return image
