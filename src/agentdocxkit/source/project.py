"""Resolve a Markdown file or a report manifest and assemble its chapters."""

from pathlib import Path

from agentdocxkit.diagnostics import Diagnostic, InputError, Location
from agentdocxkit.domain.model import Chapter, Manuscript
from agentdocxkit.domain.project import DocxCover, LayoutChecks, MinimalCover, Project
from agentdocxkit.inputs import one_line, parse_toml, read_text
from agentdocxkit.source.parser import parse_chapter

_MARKDOWN = {".md", ".markdown"}


def _cover(data, entry, invalid):
    if isinstance(data, dict) and "docx" in data:
        path = data["docx"]
        if len(data) != 1 or not one_line(path) or not path.strip():
            raise invalid("cover.docx requires a nonempty single-line path and excludes other cover fields")
        try:
            return DocxCover((entry.parent / path).resolve())
        except (OSError, RuntimeError, ValueError) as error:
            raise invalid(f"Cannot resolve cover path: {error}") from error
    if not isinstance(data, dict) or data.keys() - {"title", "subtitle", "logo", "logo_alt", "fields"}:
        raise invalid("Use cover.docx alone or configure title, subtitle, logo, logo_alt or fields")
    title, subtitle = data.get("title"), data.get("subtitle", "")
    logo, alt = data.get("logo", ""), data.get("logo_alt", "")
    if not isinstance(title, str) or not title.strip() or not all(one_line(line) for line in title.split("\n")):
        raise invalid("cover.title requires nonempty text and may span multiple lines")
    if not all(one_line(value) for value in (subtitle, logo, alt)):
        raise invalid("Cover subtitle, logo and logo_alt must be single-line strings")
    rows = data.get("fields", [])
    if not isinstance(rows, list) or any(
        not isinstance(row, dict)
        or row.keys() - {"label", "value"}
        or not one_line(row.get("label"))
        or not row["label"].strip()
        or not one_line(row.get("value", ""))
        for row in rows
    ):
        raise invalid("cover.fields requires a list of entries with a nonempty label and optional value")
    return MinimalCover(title, subtitle, logo, alt, tuple((row["label"], row.get("value", "")) for row in rows))


def _layout_checks(data, invalid):
    integers = {
        "paragraph_min_lines",
        "paragraph_max_lines",
        "section_max_pages",
        "min_pages",
        "max_pages",
        "sparse_page_max_words",
        "sparse_page_max_paragraphs",
    }
    flags = {"blank_pages", "table_splits", "captions_same_page"}
    if not isinstance(data, dict) or data.keys() - (integers | flags | {"section_heading", "heading_new_page_levels"}):
        raise invalid("Expected a layout_checks table with supported keys")
    for key, value in data.items():
        if key in integers and (type(value) is not int or not 1 <= value <= 10000):
            raise invalid(f"layout_checks.{key} must be an integer from 1 to 10000")
        if key in flags and type(value) is not bool:
            raise invalid(f"layout_checks.{key} must be a boolean")
    if not one_line(data.get("section_heading", "")):
        raise invalid("layout_checks.section_heading must be a single-line heading")
    levels = data.get("heading_new_page_levels", [])
    if not isinstance(levels, list) or any(type(level) is not int or not 1 <= level <= 6 for level in levels):
        raise invalid("layout_checks.heading_new_page_levels requires a list of integers from 1 to 6")
    checks = LayoutChecks(**(data | {"heading_new_page_levels": tuple(sorted(set(levels)))}))
    if bool(checks.section_heading.strip()) != bool(checks.section_max_pages):
        raise invalid("Set layout_checks.section_heading and section_max_pages together")
    if checks.paragraph_max_lines and checks.paragraph_min_lines > checks.paragraph_max_lines:
        raise invalid("Minimum paragraph line count exceeds maximum")
    if checks.max_pages and checks.min_pages > checks.max_pages:
        raise invalid("Minimum page count exceeds maximum")
    if bool(checks.sparse_page_max_words) != bool(checks.sparse_page_max_paragraphs):
        raise invalid("Sparse page checks require limits for both words and narrative paragraphs")
    return checks


def load_project(entry: Path) -> Project:
    entry = entry.resolve()
    if entry.suffix.lower() in _MARKDOWN:
        return Project(entry, (entry,))
    if entry.suffix.lower() != ".toml":
        raise InputError(Diagnostic(Location(entry), "Expected Markdown or a TOML project manifest", "INPUT_TYPE"))

    text = read_text(entry)
    data = parse_toml(entry, text)

    def invalid(message: str) -> InputError:
        return InputError(Diagnostic(Location(entry), message, "PROJECT_INVALID"))

    unknown = data.keys() - {"schema_version", "sources", "front_sources", "profile", "cover", "layout_checks"}
    if unknown:
        raise invalid(f"Unknown project fields: {', '.join(sorted(unknown))}")
    if type(data.get("schema_version")) is not int or data["schema_version"] != 1:
        raise invalid("Project manifest requires schema_version = 1")
    names = data.get("sources")
    if not isinstance(names, list) or not names or not all(isinstance(name, str) and name.strip() for name in names):
        raise invalid("sources requires a nonempty list of Markdown paths in document order")
    front_names = data.get("front_sources", [])
    if not isinstance(front_names, list) or not all(isinstance(name, str) and name.strip() for name in front_names):
        raise invalid("front_sources requires a list of Markdown paths")
    profile = data.get("profile")
    if "profile" in data and (not isinstance(profile, str) or Path(profile).suffix.lower() != ".toml"):
        raise invalid("profile requires a layout TOML path")
    try:
        all_sources = tuple((entry.parent / name).resolve() for name in (*front_names, *names))
        layout = (entry.parent / profile).resolve() if profile else None
    except (OSError, RuntimeError, ValueError) as error:
        raise invalid(f"Cannot resolve project path: {error}") from error
    if any(source.suffix.lower() not in _MARKDOWN for source in all_sources):
        raise invalid("All sources and front_sources entries must be Markdown files")
    if len(set(all_sources)) != len(all_sources):
        raise invalid("Duplicate Markdown file in sources or front_sources")
    cover = _cover(data["cover"], entry, invalid) if "cover" in data else None
    checks = _layout_checks(data.get("layout_checks", {}), invalid)
    return Project(entry, all_sources, layout, cover, checks, len(front_names))


def load_manuscript(project: Project) -> tuple[Manuscript, list[Diagnostic], int]:
    chapters = []
    diagnostics = []
    read_status = 0
    for index, path in enumerate(project.sources):
        try:
            source = read_text(path)
        except InputError as error:
            diagnostics.append(error.diagnostic)
            read_status = min(read_status or error.status, error.status)
            chapters.append(Chapter(path, ()))
            continue
        chapter, issues = parse_chapter(path, source)
        diagnostics.extend(issues)
        if index and (chapter.title or chapter.subtitle):
            diagnostics.append(
                Diagnostic(
                    Location(path, 1),
                    "Place the document title and subtitle in the first source file",
                    "PROJECT_METADATA_LOCATION",
                )
            )
        chapters.append(chapter)
    return Manuscript(project.entry, tuple(chapters), project.front_count), diagnostics, read_status
