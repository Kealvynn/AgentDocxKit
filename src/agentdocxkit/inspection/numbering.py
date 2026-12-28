"""Resolve the numbering that Word actually applies, independently of generated IDs."""

from dataclasses import dataclass
from itertools import zip_longest

from docx.opc.constants import RELATIONSHIP_TYPE as RT
from docx.oxml.ns import nsmap, qn

from agentdocxkit.diagnostics import Diagnostic
from agentdocxkit.domain.model import Bibliography, Heading, ListBlock, Paragraph, Quote
from agentdocxkit.ooxml import style_names


def _value(node, path, default=None):
    if node is None:
        return default
    values = node.findall(path, nsmap)
    if not values:
        return default
    if len(values) != 1 or values[0].get(qn("w:val")) is None:
        raise ValueError(path)
    return values[0].get(qn("w:val"))


def _index(root, tag, attr):
    result = {}
    for el in root.findall(qn("w:" + tag)):
        key = el.get(qn("w:" + attr))
        result[key] = el if key not in result else None
    return result


@dataclass(frozen=True)
class Label:
    group: object
    depth: int
    fmt: str
    pattern: str
    start: int = 1
    suffix: str = "tab"
    restart: bool = False


def _expected(blocks, profile, front, depth=0, quoted=False):
    for block in blocks:
        if isinstance(block, Heading):
            settings = profile.headings
            label = None
            if not front and block.number and settings.numbering != "none":
                level = settings.levels[block.level - 1]
                label = Label("headings", block.level - 1, level.format, level.pattern, suffix=level.suffix)
            yield block.location, label, style_names.heading_style(block, front)
        elif isinstance(block, Bibliography):
            pattern = profile.references.number_pattern.replace("{n}", "%1")
            for entry in block.entries:
                yield entry.location, Label("references", 0, "decimal", pattern), style_names.REFERENCES
        elif isinstance(block, Quote):
            yield from _expected(block.blocks, profile, front, depth, True)
        elif isinstance(block, ListBlock):
            config = profile.lists
            if block.ordered:
                pattern = config.ordered_pattern.replace("{n}", f"%{depth + 1}")
                label = Label(id(block), depth, "decimal", pattern, block.start, restart=True)
            else:
                label = Label(id(block), depth, "bullet", config.bullet)
            for item in block.items:
                first = item and isinstance(item[0], Paragraph)
                yield (
                    item[0].location if first else block.location,
                    label,
                    style_names.paragraph_role(depth + 1, quoted),
                )
                yield from _expected(item[1:] if first else item, profile, front, depth + 1, quoted)
        elif (depth or quoted) and isinstance(block, Paragraph):
            yield block.location, None, style_names.paragraph_role(depth, quoted)


class NumberingAudit:
    def __init__(self, document):
        self.styles = _index(document.styles.element, "style", "styleId")
        self.groups: dict[object, str] = {}
        self.owners: dict[str, object] = {}
        try:
            root = document.part.part_related_by(RT.NUMBERING).element
        except (KeyError, ValueError, AttributeError):
            self.nums: dict = {}
            self.abstracts: dict = {}
        else:
            self.nums = _index(root, "num", "numId")
            self.abstracts = _index(root, "abstractNum", "abstractNumId")

    def _properties(self, para):
        style = para.style
        current = para
        seen: set[str] = set()
        depth = None
        while current is not None:
            num_id = _value(current, "w:pPr/w:numPr/w:numId")
            if current is para:
                depth = _value(current, "w:pPr/w:numPr/w:ilvl")
            if num_id is not None:
                return num_id, depth, seen
            if style in seen:
                raise ValueError("basedOn")
            if style is None:
                break
            seen.add(style)
            current = self.styles.get(style)
            style = _value(current, "w:basedOn")
        return "0", None, seen

    def _matches(self, para, expected):
        num_id, depth, styles = self._properties(para)
        if expected is None:
            return num_id == "0"
        num = self.nums.get(num_id)
        abstract = self.abstracts.get(_value(num, "w:abstractNumId"))
        if not num_id.isdecimal() or not num_id.strip("0") or num is None or abstract is None:
            return False
        levels = _index(abstract, "lvl", "ilvl")
        if depth is None:
            # Word may drop direct numPr and retain only the style → level link.
            linked = [i for i, el in levels.items() if _value(el, "w:pStyle") in styles]
            depth = linked[0] if len(linked) == 1 else "0"
        if depth != str(expected.depth):
            return False
        overrides = _index(num, "lvlOverride", "ilvl")
        override = overrides.get(depth)
        if depth in overrides and override is None:
            return False
        level = levels.get(depth)
        if override is not None and (replacement := override.find("w:lvl", nsmap)) is not None:
            level = replacement
        if level is None or level.get(qn("w:ilvl")) != depth:
            return False
        restart = _value(override, "w:startOverride")
        return (
            (not expected.restart or restart is not None)
            and (restart or _value(level, "w:start")) == str(expected.start)
            and _value(level, "w:numFmt") == expected.fmt
            and _value(level, "w:lvlText") == expected.pattern
            and _value(level, "w:suff", "tab") == expected.suffix
            and _value(level, "w:lvlRestart") in (None, depth if depth != "0" else None)
            and self.groups.setdefault(expected.group, num_id) == num_id
            and self.owners.setdefault(num_id, expected.group) == expected.group
        )

    def compare(self, region, roles, chapter, profile, front):
        expected = list(_expected(chapter.blocks, profile, front))
        managed = {role for _, _, role in expected}
        paragraphs = (p for p in region if p.tag == qn("w:p") and roles.get(p.style) in managed)
        for spec, para in zip_longest(expected, paragraphs):
            if spec is None:
                yield Diagnostic(chapter.blocks[-1].location, "Unexpected numbered paragraphs", "DOCX_SOURCE_NUMBERING")
                break
            location, label, role = spec
            try:
                if para is not None and roles.get(para.style) == role and self._matches(para, label):
                    continue
            except ValueError:
                pass
            code = "DOCX_REFERENCE_NUMBERING" if role == style_names.REFERENCES else "DOCX_SOURCE_NUMBERING"
            wanted = (
                f"level {label.depth + 1} with pattern {label.pattern} starting at {label.start}"
                if label
                else "unnumbered"
            )
            yield Diagnostic(
                location, f"Expected {role} to be {wanted}. Check numbering definitions, grouping and restarts.", code
            )
