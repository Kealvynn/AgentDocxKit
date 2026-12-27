"""Typed, resolved layout settings and field constraints."""

from dataclasses import dataclass, field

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
