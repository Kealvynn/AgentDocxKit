"""Resolve a Markdown file or a report manifest and assemble its chapters."""

from dataclasses import dataclass
from pathlib import Path
import tomllib

from .diagnostics import Diagnostic, InputError, Location, toml_error_line
from .model import Manuscript
from .parser import parse_manuscript


_MARKDOWN = {".md", ".markdown"}


@dataclass(frozen=True)
class Project:
    entry: Path
    sources: tuple[Path, ...]
    profile: Path | None = None


def _read(path: Path) -> str:
    try:
        return path.read_text(encoding="utf-8-sig")
    except UnicodeDecodeError as error:
        raise InputError(Diagnostic(
            Location(path), f"文件须使用 UTF-8，第 {error.start + 1} 字节附近有无效编码", "INPUT_ENCODING"
        )) from error
    except OSError as error:
        raise InputError(Diagnostic(Location(path), f"无法读取输入：{error.strerror or error}", "INPUT_READ_FAILED"), 1) from error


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

    unknown = data.keys() - {"schema_version", "sources", "profile"}
    if unknown:
        raise invalid(f"未知项目字段：{', '.join(sorted(unknown))}")
    if type(data.get("schema_version")) is not int or data["schema_version"] != 1:
        raise invalid("项目清单须指定 schema_version = 1")
    names = data.get("sources")
    if not isinstance(names, list) or not names or not all(isinstance(name, str) and name.strip() for name in names):
        raise invalid("sources 须为按文档顺序排列的非空 Markdown 路径列表")
    profile = data.get("profile")
    if "profile" in data and (not isinstance(profile, str) or Path(profile).suffix.lower() != ".toml"):
        raise invalid("profile 须为版式 TOML 路径")
    try:
        sources = tuple((entry.parent / name).resolve() for name in names)
        layout = (entry.parent / profile).resolve() if profile else None
    except (OSError, RuntimeError, ValueError) as error:
        raise invalid(f"无法解析项目路径：{error}") from error
    if any(source.suffix.lower() not in _MARKDOWN for source in sources):
        raise invalid("sources 中的每项都须为 Markdown 文件")
    if len(set(sources)) != len(sources):
        raise invalid("sources 含重复的 Markdown 文件")
    return Project(entry, sources, layout)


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
    return Manuscript(project.entry, title, subtitle, tuple(blocks), project.sources), diagnostics
