"""Prepare resources once per manuscript, retaining per-occurrence diagnostics."""

from collections.abc import Mapping
from dataclasses import dataclass
from pathlib import Path
from types import MappingProxyType
from urllib.parse import unquote

from lxml.etree import _Element

from agentdocxkit.diagnostics import Diagnostic, Location
from agentdocxkit.domain.layout import Profile
from agentdocxkit.domain.model import Figure
from agentdocxkit.domain.project import DocxCover, MinimalCover, Project
from agentdocxkit.domain.semantics import ResourceRequest
from agentdocxkit.ooxml.cover import PreparedDocxCover, prepare_docx_cover
from agentdocxkit.ooxml.images import ImageCache, PreparedImage
from agentdocxkit.ooxml.math import MathError, latex_to_omml


@dataclass(frozen=True)
class PreparedResources:
    images: Mapping[Location, PreparedImage]
    math: Mapping[str, _Element]
    cover_logo: PreparedImage | None
    cover_docx: PreparedDocxCover | None

    @property
    def input_paths(self) -> set[Path]:
        paths = {image.path for image in self.images.values()}
        if self.cover_logo:
            paths.add(self.cover_logo.path)
        if self.cover_docx:
            paths.add(self.cover_docx.path)
        return paths


def prepare_resources(
    requests: tuple[ResourceRequest, ...], profile: Profile, project: Project, diagnostics: list[Diagnostic]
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
        latex, location = request.latex, request.location
        if latex in math:
            continue
        if latex not in failures:
            try:
                math[latex] = latex_to_omml(latex)
                continue
            except MathError as error:
                failures[latex] = str(error)
            except RecursionError:
                failures[latex] = "Equation nesting too deep"
        diagnostics.append(Diagnostic(location, failures[latex], "MATH_INVALID"))
    return PreparedResources(MappingProxyType(images), MappingProxyType(math), logo, external)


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
                block.attributes_location or block.location,
                "Image width must be positive and fit the text area",
                "DOCUMENT_INVALID",
            )
        )
        return
    if not block.path:
        diagnostics.append(
            Diagnostic(
                block.location,
                "Unresolved image placeholders remain",
                "FIGURE_PLACEHOLDER",
                "Provide local image files for final delivery.",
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
