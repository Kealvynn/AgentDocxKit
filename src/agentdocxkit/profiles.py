"""Read independent TOML layouts and validate the fields used by the renderer."""

import re
from dataclasses import dataclass, field, fields
from functools import cache
from importlib.resources import files
from pathlib import Path
from typing import Any, get_type_hints

from docx import Document
from docx.enum.style import WD_STYLE_TYPE

from .diagnostics import Diagnostic, InputError, Location
from .inputs import one_line, parse_toml, read_text

_ALIGN = ("left", "center", "right", "justify")
_POSITION = _ALIGN[:3]


@dataclass(frozen=True)
class Page:
    width_cm: float
    height_cm: float
    top_cm: float = field(metadata={"range": (0, 400)})
    bottom_cm: float = field(metadata={"range": (0, 400)})
    left_cm: float = field(metadata={"range": (0, 400)})
    right_cm: float = field(metadata={"range": (0, 400)})

    @property
    def body_width(self) -> float:
        return self.width_cm - self.left_cm - self.right_cm


@dataclass(frozen=True)
class Typography:
    language: str = field(metadata={"format": "language"})
    east_asia_language: str = field(metadata={"format": "language"})
    font: str
    east_asia_font: str = field(metadata={"allow_empty": True})
    math_font: str
    code_font: str
    code_pt: float = field(metadata={"range": (0.5, 400)})
    color: str = field(metadata={"format": "color"})
    hyperlink_color: str = field(metadata={"format": "color"})
    hyperlink_underline: bool


@dataclass(frozen=True, kw_only=True)
class RoleFonts:
    font: str = field(default="", metadata={"allow_empty": True})
    east_asia_font: str = field(default="", metadata={"allow_empty": True})


@dataclass(frozen=True)
class Body(RoleFonts):
    size_pt: float = field(metadata={"range": (0.5, 400)})
    line_spacing: float
    line_spacing_rule: str = field(metadata={"choices": ("multiple", "exact", "at_least")})
    first_line_chars: float = field(metadata={"range": (0, 400)})
    alignment: str = field(metadata={"choices": _ALIGN})
    before_pt: float = field(metadata={"range": (0, 400)})
    after_pt: float = field(metadata={"range": (0, 400)})
    keep_together: bool


@dataclass(frozen=True)
class Title(RoleFonts):
    size_pt: float = field(metadata={"range": (0.5, 400)})
    alignment: str = field(metadata={"choices": _ALIGN})
    bold: bool
    line_spacing: float
    line_spacing_rule: str = field(metadata={"choices": ("multiple", "exact", "at_least")})
    before_pt: float = field(metadata={"range": (0, 400)})
    after_pt: float = field(metadata={"range": (0, 400)})


@dataclass(frozen=True)
class HeadingLevel:
    size_pt: float = field(metadata={"range": (0.5, 400)})
    format: str
    pattern: str
    suffix: str
    alignment: str | None = field(default=None, metadata={"choices": _ALIGN})
    page_break_before: bool = False


@dataclass(frozen=True)
class Headings(RoleFonts):
    numbering: str = field(metadata={"choices": ("none", "decimal", "custom")})
    levels: tuple[HeadingLevel, ...]
    alignment: str = field(metadata={"choices": _ALIGN})
    bold: bool
    before_lines: float = field(metadata={"range": (0, 400)})
    after_lines: float = field(metadata={"range": (0, 400)})
    keep_with_next: bool


@dataclass(frozen=True)
class Caption(RoleFonts):
    number_pattern: str = field(metadata={"format": "sequence"})
    separator: str = field(metadata={"allow_empty": True})
    position: str = field(metadata={"choices": ("above", "below")})
    size_pt: float = field(metadata={"range": (0.5, 400)})
    alignment: str = field(metadata={"choices": _ALIGN})
    bold: bool
    before_lines: float = field(metadata={"range": (0, 400)})
    after_lines: float = field(metadata={"range": (0, 400)})
    keep_with_object: bool

    @property
    def above(self) -> bool:
        return self.position == "above"


@dataclass(frozen=True)
class Tables(RoleFonts):
    style: str
    alignment: str = field(metadata={"choices": _POSITION})
    cell_alignment: str = field(metadata={"choices": _ALIGN})
    vertical_alignment: str = field(metadata={"choices": ("top", "center", "bottom")})
    size_pt: float = field(metadata={"range": (0.5, 400)})
    borders: str = field(metadata={"choices": ("style", "none", "grid", "horizontal")})
    border_color: str = field(metadata={"format": "color"})
    border_width_pt: float = field(metadata={"range": (0.125, 12)})
    padding_x_cm: float = field(metadata={"range": (0, 400)})
    padding_y_cm: float = field(metadata={"range": (0, 400)})
    autofit: bool
    repeat_header: bool
    header_bold: bool
    split_rows: bool
    keep_together: bool
    merge_first_column: bool


@dataclass(frozen=True)
class Code:
    fill_color: str = field(metadata={"format": "color"})
    border_color: str = field(metadata={"format": "color"})
    border_width_pt: float = field(metadata={"range": (0.125, 12)})
    padding_x_cm: float = field(metadata={"range": (0, 2)})
    padding_y_cm: float = field(metadata={"range": (0, 2)})


@dataclass(frozen=True)
class Figures:
    width_cm: float
    alignment: str = field(metadata={"choices": _ALIGN})
    placeholder: str = field(metadata={"allow_empty": True})
    placeholder_color: str = field(metadata={"format": "color"})


@dataclass(frozen=True)
class Equations:
    alignment: str = field(metadata={"choices": _POSITION})
    number_side: str = field(metadata={"choices": ("left", "right")})
    number_pattern: str = field(metadata={"format": "sequence"})


@dataclass(frozen=True)
class References(RoleFonts):
    heading: str = field(metadata={"allow_empty": True})
    heading_size_pt: float = field(metadata={"range": (0.5, 400)})
    heading_alignment: str = field(metadata={"choices": _ALIGN})
    heading_spacing_lines: float = field(metadata={"range": (0, 400)})
    number_pattern: str = field(metadata={"format": "sequence"})
    new_page: bool
    toc_level: int = field(metadata={"range": (0, 6)})
    size_pt: float = field(metadata={"range": (0.5, 400)})
    alignment: str = field(metadata={"choices": _ALIGN})
    indent_cm: float


@dataclass(frozen=True)
class Footer(RoleFonts):
    page_numbers: bool
    size_pt: float = field(metadata={"range": (0.5, 400)})
    alignment: str = field(metadata={"choices": _ALIGN})
    distance_cm: float = field(metadata={"range": (0, 400)})
    number_pattern: str = field(metadata={"format": "sequence"})
    start_page: int = field(metadata={"range": (0, 32767)})


@dataclass(frozen=True)
class Contents:
    enabled: bool
    title: str
    first_level: int = field(metadata={"range": (1, 6)})
    last_level: int = field(metadata={"range": (1, 6)})
    line_spacing: float = field(metadata={"range": (0, 8)})


@dataclass(frozen=True)
class CoverLayout(RoleFonts):
    logo_width_cm: float
    title_size_pt: float = field(metadata={"range": (0.5, 400)})
    field_size_pt: float = field(metadata={"range": (0.5, 400)})
    title_before_pt: float = field(metadata={"range": (0, 400)})
    subtitle_after_pt: float = field(metadata={"range": (0, 400)})


@dataclass(frozen=True)
class Lists:
    indent_cm: float
    hanging_cm: float
    bullet: str
    ordered_pattern: str = field(metadata={"format": "sequence"})


@dataclass(frozen=True)
class Quotes:
    indent_cm: float
    italic: bool


@dataclass(frozen=True)
class Rules:
    color: str = field(metadata={"format": "color"})
    width_pt: float = field(metadata={"range": (0.125, 12)})


@dataclass(frozen=True)
class Profile:
    page: Page
    typography: Typography
    body: Body
    title: Title
    subtitle: Title
    headings: Headings
    figure_caption: Caption
    table_caption: Caption
    code_caption: Caption
    code: Code
    tables: Tables
    figures: Figures
    equations: Equations
    references: References
    footer: Footer
    contents: Contents
    cover: CoverLayout
    lists: Lists
    quotes: Quotes
    rules: Rules


_FORMATS = {
    "decimal",
    "decimalZero",
    "lowerLetter",
    "upperLetter",
    "lowerRoman",
    "upperRoman",
    "chineseCounting",
    "chineseCountingThousand",
    "ideographDigital",
}
_SUFFIXES = {"space", "nothing", "tab"}
_COLOUR = re.compile(r"[0-9a-fA-F]{6}")
_LEVEL_TOKEN = re.compile(r"%([1-9])(?![0-9])")


def _number(value: object, low: float = 0, high: float = 400) -> bool:
    return isinstance(value, (int, float)) and not isinstance(value, bool) and low <= value <= high


def _valid_pattern(value: str) -> bool:
    rest = value.replace("{n}", "", 1)
    return value.count("{n}") == 1 and not any(c in rest for c in "{}%") and len(value) <= 160


def _valid_value(setting, value) -> bool:
    rules = setting.metadata
    if setting.type is bool:
        return type(value) is bool
    if setting.type is int and type(value) is not int:
        return False
    if setting.type in (str, str | None):
        if not one_line(value) or not (value.strip() or rules.get("allow_empty")):
            return False
        if rules.get("format") == "sequence":
            return _valid_pattern(value)
        if rules.get("format") == "language":
            return bool(re.fullmatch(r"[A-Za-z]{2,3}(?:-[A-Za-z]{4})?(?:-(?:[A-Za-z]{2}|[0-9]{3}))?", value))
        if rules.get("format") == "color":
            return bool(_COLOUR.fullmatch(value))
        return "choices" not in rules or value in rules["choices"]
    return _number(value, *rules.get("range", (0.01, 400)))


def configuration_fields() -> dict[str, tuple[str, ...]]:
    """Derive the configuration reference from the field declarations."""
    return {
        section.name: tuple(setting.name for setting in fields(get_type_hints(Profile)[section.name]))
        for section in fields(Profile)
    }


def _heading_levels(items: object, custom: bool, error) -> tuple[HeadingLevel, ...]:
    if not isinstance(items, list) or not 1 <= len(items) <= 6:
        raise error("headings.levels 须包含一至六级配置", "levels", "headings")
    settings = {setting.name: setting for setting in fields(HeadingLevel)}
    result = []
    for depth, level in enumerate(items, 1):
        if (
            not isinstance(level, dict)
            or level.keys() - settings.keys()
            or not _valid_value(settings["size_pt"], level.get("size_pt"))
        ):
            raise error(f"第 {depth} 级标题的字段或字号无效", "levels", "headings")
        alignment = level.get("alignment")
        page_break = level.get("page_break_before", False)
        if any(
            key in level and not _valid_value(settings[key], level[key]) for key in ("alignment", "page_break_before")
        ):
            raise error(f"第 {depth} 级标题的 alignment 或 page_break_before 无效", "levels", "headings")
        if not custom:
            result.append(
                HeadingLevel(
                    level["size_pt"],
                    "decimal",
                    ".".join(f"%{i}" for i in range(1, depth + 1)),
                    "space",
                    alignment,
                    page_break,
                )
            )
            continue
        fmt, pattern, suffix = level.get("format"), level.get("pattern"), level.get("suffix", "space")
        if not isinstance(fmt, str) or fmt not in _FORMATS or not isinstance(suffix, str) or suffix not in _SUFFIXES:
            raise error(f"第 {depth} 级标题须指定合法的 format 和 suffix", "levels", "headings")
        if not isinstance(pattern, str) or not one_line(pattern):
            raise error(f"第 {depth} 级标题缺少编号模板 pattern", "levels", "headings")
        tokens = {int(item) for item in _LEVEL_TOKEN.findall(pattern)}
        if depth not in tokens or max(tokens) > depth or "%" in _LEVEL_TOKEN.sub("", pattern) or len(pattern) > 160:
            raise error(f"第 {depth} 级编号模板须包含 %{depth} 且只可引用当前和上级编号", "levels", "headings")
        result.append(HeadingLevel(level["size_pt"], fmt, pattern, suffix, alignment, page_break))
    return tuple(result)


@cache
def _defaults() -> dict:
    source = files("agentdocxkit").joinpath("layouts", "default.toml")
    return parse_toml(Path("agentdocxkit/layouts/default.toml"), source.read_text(encoding="utf-8"), profile=True)


@cache
def _word_table_styles() -> frozenset[str]:
    return frozenset(style.name for style in Document().styles if style.type == WD_STYLE_TYPE.TABLE)


def load_profile(path: Path | str | None = None, *, chapter_count: int = 0) -> Profile:
    defaults = _defaults()
    text = ""
    if path is None:
        path = Path("agentdocxkit/layouts/default.toml")
        data = {"schema_version": defaults["schema_version"]}
    else:
        path = Path(path)
        if path.suffix.lower() != ".toml":
            raise InputError(Diagnostic(Location(path), "版式须为 TOML 文件路径", "PROFILE_TYPE"))
        text = read_text(path, profile=True)
        data = parse_toml(path, text, profile=True)

    def error(message: str, key: str, section: str | None = None) -> InputError:
        current = None
        for number, line in enumerate(text.splitlines(), 1):
            header = re.match(r"^\s*\[([^\]]+)\]", line)
            if header:
                current = header[1]
            if (current == section and re.match(rf"^\s*{re.escape(key)}\s*=", line)) or (
                section is None and header and header[1] == key
            ):
                return InputError(Diagnostic(Location(path, number), message, "PROFILE_INVALID"))
        return InputError(Diagnostic(Location(path), message, "PROFILE_INVALID"))

    version = data.pop("schema_version", None)
    if type(version) is not int or version != 1:
        raise error("版式必须指定 schema_version = 1", "schema_version")

    sections = get_type_hints(Profile)
    for section, values in data.items():
        if section not in sections or not isinstance(values, dict):
            raise error(f"未知版式配置节：{section}", section)

    groups: dict[str, Any] = {}
    for section, group in sections.items():
        values = defaults[section] | data.get(section, {})
        if section == "contents" and values["enabled"] == "auto":
            values["enabled"] = chapter_count >= 2 and values["first_level"] == 1
        settings = {item.name: item for item in fields(group)}
        for key, value in values.items():
            if key not in settings:
                raise error(f"未知版式配置项：{section}.{key}", key, section)
            if key != "levels" and not _valid_value(settings[key], value):
                rules = settings[key].metadata
                detail = "，可用值为 " + "、".join(rules["choices"]) if "choices" in rules else ""
                if rules.get("format") == "sequence":
                    detail = "，须恰好包含一个 {n} 序号标记"
                if rules.get("format") == "language":
                    detail = "，请使用语言标签，如 en-US 或 zh-CN"
                raise error(f"无效的版式值：{section}.{key}{detail}", key, section)
        if section == "headings":
            values["levels"] = _heading_levels(values["levels"], values["numbering"] == "custom", error)
        if group in (Body, Title) and values["line_spacing_rule"] != "multiple" and values["line_spacing"] < 0.5:
            raise error("固定或最小行距须至少为 0.5 磅", "line_spacing", section)
        if issubclass(group, RoleFonts):
            typography = groups["typography"]
            values["font"] = values.get("font") or typography.font
            values["east_asia_font"] = values.get("east_asia_font") or typography.east_asia_font or typography.font
        groups[section] = group(**values)

    return _validate_profile(Profile(**groups), error)


def _validate_profile(profile: Profile, error) -> Profile:
    if profile.contents.first_level > profile.contents.last_level:
        raise error("目录的起始级别须小于或等于结束级别", "first_level", "contents")
    page = profile.page
    if max(page.width_cm, page.height_cm) > 55.88:
        raise error("Word 页面宽度和高度不能超过 55.88 cm", "page")
    if page.body_width <= 0 or page.height_cm <= page.top_cm + page.bottom_cm:
        raise error("页边距必须在页面内留出可用版心", "page")
    if profile.tables.style not in _word_table_styles():
        raise error("未知的 Word 表格样式名称", "style", "tables")
    if profile.equations.alignment == profile.equations.number_side:
        raise error("公式和编号须位于不同位置", "number_side", "equations")
    if profile.lists.hanging_cm > profile.lists.indent_cm:
        raise error("列表的悬挂缩进不得大于单级缩进", "hanging_cm", "lists")
    return profile
