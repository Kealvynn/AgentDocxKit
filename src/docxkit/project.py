"""Resolve a Markdown file or a report manifest and assemble its chapters."""

from dataclasses import dataclass
from pathlib import Path
from struct import error as StructError
import tomllib

from docx.image.exceptions import InvalidImageStreamError, UnexpectedEndOfFileError, UnrecognizedImageError
from docx.image.image import Image

from .diagnostics import Diagnostic, InputError, Location, toml_error_line
from .model import Manuscript
from .parser import parse_manuscript


_MARKDOWN = {".md", ".markdown"}


@dataclass(frozen=True)
class Cover:
    title: str
    subtitle: str = ""
    logo: bytes | None = None
    logo_alt: str = ""
    fields: tuple[tuple[str, str], ...] = ()


@dataclass(frozen=True)
class LayoutChecks:
    paragraph_min_lines: int = 0
    paragraph_max_lines: int = 0
    section_heading: str = ""
    section_max_pages: int = 0
    blank_pages: bool = True
    table_splits: bool = False
    min_pages: int = 0
    max_pages: int = 0
    heading_new_page_levels: tuple[int, ...] = ()
    captions_same_page: bool = False
    sparse_page_max_words: int = 0
    sparse_page_max_paragraphs: int = 0


@dataclass(frozen=True)
class Project:
    entry: Path
    sources: tuple[Path, ...]
    profile: Path | None = None
    cover: Cover | None = None
    layout_checks: LayoutChecks = LayoutChecks()
    front_sources: tuple[Path, ...] = ()


def _read(path: Path) -> str:
    try:
        return path.read_text(encoding="utf-8-sig")
    except UnicodeDecodeError as error:
        raise InputError(Diagnostic(
            Location(path), f"文件须使用 UTF-8，第 {error.start + 1} 字节附近有无效编码", "INPUT_ENCODING"
        )) from error
    except OSError as error:
        raise InputError(Diagnostic(Location(path), f"无法读取输入：{error.strerror or error}", "INPUT_READ_FAILED"), 1) from error


def _cover(data, entry, invalid):
    if not isinstance(data, dict) or data.keys() - {"title", "subtitle", "logo", "logo_alt", "fields"}:
        raise invalid("cover 须使用 title、subtitle、logo、logo_alt 或 fields")
    title, subtitle = data.get("title"), data.get("subtitle", "")
    logo, alt = data.get("logo", ""), data.get("logo_alt", "")
    if not isinstance(title, str) or not title.strip() or not all(_one_line(line) for line in title.split("\n")):
        raise invalid("cover.title 须为非空文字，可用换行分行")
    if not all(_one_line(value) for value in (subtitle, logo, alt)):
        raise invalid("cover.subtitle、logo 和 logo_alt 须为单行文字")
    rows = data.get("fields", [])
    if not isinstance(rows, list) or any(
        not isinstance(row, dict) or row.keys() - {"label", "value"} or
        not _one_line(row.get("label")) or not row["label"].strip() or not _one_line(row.get("value", ""))
        for row in rows
    ):
        raise invalid("cover.fields 须为含非空 label 和可选 value 的列表")
    image = None
    if logo:
        try:
            image = (entry.parent / logo).read_bytes()
            dimensions = Image.from_blob(image)
            if min(dimensions.px_width, dimensions.px_height, dimensions.horz_dpi, dimensions.vert_dpi) <= 0:
                raise InvalidImageStreamError()
        except (OSError, ValueError, StructError, IndexError, InvalidImageStreamError, UnexpectedEndOfFileError,
                UnrecognizedImageError) as error:
            raise invalid(f"无法读取 cover.logo 对应的本地图像：{logo}") from error
    return Cover(title, subtitle, image, alt, tuple((row["label"], row.get("value", "")) for row in rows))


def _one_line(value):
    return isinstance(value, str) and all(ord(char) >= 32 and char not in "\ufffe\uffff" for char in value)


def _layout_checks(data, invalid):
    integers = {"paragraph_min_lines", "paragraph_max_lines", "section_max_pages", "min_pages", "max_pages",
                "sparse_page_max_words", "sparse_page_max_paragraphs"}
    flags = {"blank_pages", "table_splits", "captions_same_page"}
    if not isinstance(data, dict) or data.keys() - (integers | flags | {"section_heading", "heading_new_page_levels"}):
        raise invalid("layout_checks 包含未知字段或不是 TOML 表")
    for key, value in data.items():
        if key in integers and (type(value) is not int or not 1 <= value <= 10000):
            raise invalid(f"layout_checks.{key} 须为 1 至 10000 的整数")
        if key in flags and type(value) is not bool:
            raise invalid(f"layout_checks.{key} 须为布尔值")
    if not _one_line(data.get("section_heading", "")):
        raise invalid("layout_checks.section_heading 须为单行标题文字")
    levels = data.get("heading_new_page_levels", [])
    if not isinstance(levels, list) or any(type(level) is not int or not 1 <= level <= 6 for level in levels):
        raise invalid("layout_checks.heading_new_page_levels 须为 1 至 6 的整数列表")
    checks = LayoutChecks(**(data | {"heading_new_page_levels": tuple(sorted(set(levels)))}))
    if bool(checks.section_heading.strip()) != bool(checks.section_max_pages):
        raise invalid("layout_checks.section_heading 和 section_max_pages 须一起设置")
    if checks.paragraph_max_lines and checks.paragraph_min_lines > checks.paragraph_max_lines:
        raise invalid("段落最少行数须小于或等于最多行数")
    if checks.max_pages and checks.min_pages > checks.max_pages:
        raise invalid("最少页数须小于或等于最多页数")
    if bool(checks.sparse_page_max_words) != bool(checks.sparse_page_max_paragraphs):
        raise invalid("稀疏页提示须同时指定最大词数和最大叙述段落数")
    return checks


def load_project(entry: Path) -> Project:
    entry = entry.resolve()
    if entry.suffix.lower() in _MARKDOWN:
        return Project(entry, (entry,))
    if entry.suffix.lower() != ".toml":
        raise InputError(Diagnostic(Location(entry), "输入须为 Markdown 或项目清单 TOML", "INPUT_TYPE"))

    text = _read(entry)
    try:
        data = tomllib.loads(text)
    except tomllib.TOMLDecodeError as error:
        raise InputError(Diagnostic(Location(entry, toml_error_line(error, text)),
                                    f"无效的项目 TOML：{error}", "PROJECT_TOML_INVALID")) from error

    def invalid(message: str) -> InputError:
        return InputError(Diagnostic(Location(entry), message, "PROJECT_INVALID"))

    unknown = data.keys() - {"schema_version", "sources", "front_sources", "profile", "cover", "layout_checks"}
    if unknown:
        raise invalid(f"未知项目字段：{', '.join(sorted(unknown))}")
    if type(data.get("schema_version")) is not int or data["schema_version"] != 1:
        raise invalid("项目清单须指定 schema_version = 1")
    names = data.get("sources")
    if not isinstance(names, list) or not names or not all(isinstance(name, str) and name.strip() for name in names):
        raise invalid("sources 须为按文档顺序排列的非空 Markdown 路径列表")
    front_names = data.get("front_sources", [])
    if not isinstance(front_names, list) or not all(isinstance(name, str) and name.strip() for name in front_names):
        raise invalid("front_sources 须为 Markdown 路径列表")
    profile = data.get("profile")
    if "profile" in data and (not isinstance(profile, str) or Path(profile).suffix.lower() != ".toml"):
        raise invalid("profile 须为版式 TOML 路径")
    try:
        front = tuple((entry.parent / name).resolve() for name in front_names)
        sources = tuple((entry.parent / name).resolve() for name in names)
        layout = (entry.parent / profile).resolve() if profile else None
    except (OSError, RuntimeError, ValueError) as error:
        raise invalid(f"无法解析项目路径：{error}") from error
    all_sources = front + sources
    if any(source.suffix.lower() not in _MARKDOWN for source in all_sources):
        raise invalid("sources 与 front_sources 中的每项都须为 Markdown 文件")
    if len(set(all_sources)) != len(all_sources):
        raise invalid("sources 和 front_sources 含重复的 Markdown 文件")
    cover = _cover(data["cover"], entry, invalid) if "cover" in data else None
    checks = _layout_checks(data.get("layout_checks", {}), invalid)
    return Project(entry, all_sources, layout, cover, checks, front)


def load_manuscript(project: Project) -> tuple[Manuscript, list[Diagnostic]]:
    blocks = []
    diagnostics = []
    title = subtitle = ""
    for index, path in enumerate(project.sources):
        manuscript, issues = parse_manuscript(path, _read(path))
        diagnostics.extend(issues)
        if index == 0:
            title, subtitle = manuscript.title, manuscript.subtitle
        elif manuscript.title or manuscript.subtitle:
            diagnostics.append(Diagnostic(Location(path, 1), "文档标题和副标题须放在第一份源稿",
                                          "PROJECT_METADATA_LOCATION"))
        blocks.extend(manuscript.blocks)
    return Manuscript(project.entry, title, subtitle, tuple(blocks), project.sources, project.front_sources), diagnostics
