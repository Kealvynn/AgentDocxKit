"""Prepare resources once per manuscript, retaining per-occurrence diagnostics."""

from dataclasses import dataclass
from urllib.parse import unquote

from lxml.etree import _Element

from .cover_docx import PreparedDocxCover, prepare_docx_cover
from .diagnostics import Diagnostic, Location
from .images import ImageCache, PreparedImage
from .math import MathError, latex_to_omml
from .model import Figure
from .profiles import Profile
from .project import DocxCover, MinimalCover, Project

ResourceRequest = Figure | tuple[str, Location]


@dataclass(frozen=True)
class PreparedResources:
    images: dict[Location, PreparedImage]
    math: dict[str, _Element]
    cover_logo: PreparedImage | None
    cover_docx: PreparedDocxCover | None


def prepare_resources(
    requests: list[ResourceRequest], profile: Profile, project: Project, diagnostics: list[Diagnostic]
) -> PreparedResources:
    cache = ImageCache()
    images: dict[Location, PreparedImage] = {}
    math: dict[str, _Element] = {}
    failures: dict[str, str] = {}
    cover = project.cover
    logo = None
    external = prepare_docx_cover(cover.path, diagnostics, profile.typography) if isinstance(cover, DocxCover) else None
    if isinstance(cover, MinimalCover) and cover.logo:
        logo, issue = cache.load(
            Location(project.entry), cover.logo, min(profile.cover.logo_width_cm, profile.page.body_width)
        )
        if issue:
            diagnostics.append(issue)
    for request in requests:
        if isinstance(request, Figure):
            _figure(request, profile, cache, images, diagnostics)
            continue
        latex, location = request
        if latex in math:
            continue
        if latex not in failures:
            try:
                math[latex] = latex_to_omml(latex)
                continue
            except MathError as error:
                failures[latex] = str(error)
            except RecursionError:
                failures[latex] = "公式嵌套层级过深"
        diagnostics.append(Diagnostic(location, failures[latex], "MATH_INVALID"))
    return PreparedResources(images, math, logo, external)


def _figure(
    block: Figure,
    profile: Profile,
    cache: ImageCache,
    images: dict[Location, PreparedImage],
    diagnostics: list[Diagnostic],
) -> None:
    width = block.width_cm
    if width is not None and not 0 < width <= profile.page.body_width + 1e-8:
        diagnostics.append(
            Diagnostic(
                block.attributes_location or block.location, "图片宽度必须为正数且不能超出版心", "DOCUMENT_INVALID"
            )
        )
        return
    if not block.path:
        diagnostics.append(
            Diagnostic(
                block.location,
                "稿件仍有未提供文件的图片占位",
                "FIGURE_PLACEHOLDER",
                "正式交付时提供对应的本地图片文件。",
                severity="warning",
            )
        )
        return
    data, issue = cache.load(
        block.location,
        unquote(block.path),
        min(width if width is not None else profile.figures.width_cm, profile.page.body_width),
        block.attributes_location,
    )
    if issue:
        diagnostics.append(issue)
    if data is not None:
        images[block.location] = data
