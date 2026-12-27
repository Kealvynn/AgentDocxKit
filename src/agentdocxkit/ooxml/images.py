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
from docx.shared import Cm, Length
from PIL import Image as RasterImage
from PIL import ImageSequence

from agentdocxkit.diagnostics import Diagnostic, Location
from agentdocxkit.inputs import URI_SCHEME

_WINDOWS_DRIVE = re.compile(r"^[a-z]:[/\\]", re.IGNORECASE)


@dataclass(frozen=True)
class PreparedImage:
    path: Path
    data: bytes
    width: Length
    height: Length

    def insert(self, run, alt: str, *, drawing_id: int | None = None) -> None:
        # Same relationship and XML creation as Run.add_picture, without rescanning the full story.
        rel, image = run.part.get_or_add_image(BytesIO(self.data))
        if drawing_id is None:
            drawing_id = run.part.next_id
        inline = CT_Inline.new_pic_inline(drawing_id, rel, image.filename, self.width, self.height)
        if alt:
            inline.docPr.set("descr", alt)
        run._r.add_drawing(inline)


class ImageCache:
    def __init__(self):
        self._results: dict[Path, Image | tuple[str, str]] = {}

    def load(
        self, location: Location, name: str, width_cm: float, size_location: Location | None = None
    ) -> tuple[PreparedImage | None, Diagnostic | None]:
        if re.match(r"[/\\]{2}", name) or (URI_SCHEME.match(name) and not _WINDOWS_DRIVE.match(name)):
            return None, Diagnostic(location, "Images require local paths", "IMAGE_INVALID")
        try:
            path = (location.path.parent / name).resolve()
        except (OSError, RuntimeError, ValueError) as error:
            return None, Diagnostic(location, f"Cannot resolve image path {name}: {error}", "IMAGE_READ_FAILED")
        if path not in self._results:
            self._results[path] = _read_image(path)
        result = self._results[path]
        if isinstance(result, Image):
            width, height = result.scaled_dimensions(width=Cm(width_cm))
            if min(width, height) < 1:
                return None, Diagnostic(
                    size_location or location,
                    f"Scaled image {name} measures {width} × {height} EMU. Both dimensions must be positive.",
                    "IMAGE_SIZE_INVALID",
                )
            return PreparedImage(path, result.blob, width, height), None
        code, message = result
        return None, Diagnostic(
            location, message, code, "Check the path relative to the declaring file and verify the image format."
        )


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
        return "IMAGE_READ_FAILED", f"Cannot read image {path}: {error}"
    if unsupported_vector(data):
        return "IMAGE_UNVERIFIED", f"Cannot validate EMF/WMF. Convert to PNG: {path}"
    image = decode_image(data)
    if image is None:
        return "IMAGE_INVALID", f"Corrupt or unsupported image: {path}"
    return image


def decode_image(data: bytes) -> Image | None:
    try:
        try:
            image = Image.from_blob(data)
        except Exception as error:
            # python-docx raises plain Exception for a truncated JPEG marker.
            if type(error) is Exception and str(error) == "unexpected end of file":
                return None
            raise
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
