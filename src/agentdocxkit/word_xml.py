"""Low-level WordprocessingML for numbering, fields and styles."""

from dataclasses import dataclass
from hashlib import sha256
from os.path import relpath
from pathlib import Path

from docx.oxml import OxmlElement
from docx.oxml.ns import qn


def bookmark_name(key: str) -> str:
    return "_ADK" + sha256(key.encode("utf-8")).hexdigest()[:32]


def source_bookmark(source: int, line: int, kind: str) -> str:
    return f"_ADKS{source}_{line}_{kind}"


# Desktop Word refuses rows with more cells, even in schema-valid packages.
MAX_TABLE_CELLS = 63

PROFILE_PREFIX = "urn:agentdocxkit:profile:sha256:"
TOC_PLACEHOLDER = "…"
BODY_BOOKMARK = "_ADKBodyStart"
SOURCE_PATTERN = r"^_ADKS(\d+)_(\d+)_[chfpt]$"


def chapter_bookmark(entry: Path, source: Path) -> str:
    try:
        identity = Path(relpath(source, entry.parent)).as_posix()
    except ValueError:  # A Windows project can refer to a source on another drive.
        identity = source.as_posix()
    return "_ADKC" + sha256(identity.encode("utf-8")).hexdigest()[:32]


def node(tag, **attributes):
    element = OxmlElement(f"w:{tag}")
    for name, value in attributes.items():
        element.set(qn(f"w:{name}"), str(value))
    return element


def fonts(rpr, name, east_asia=None):
    fonts = rpr.find(qn("w:rFonts"))
    if fonts is None:
        fonts = node("rFonts")
        rpr.insert(0, fonts)
    for theme in ("asciiTheme", "hAnsiTheme", "eastAsiaTheme", "csTheme", "cstheme"):
        fonts.attrib.pop(qn(f"w:{theme}"), None)
    for attribute in ("ascii", "hAnsi", "eastAsia", "cs"):
        fonts.set(qn(f"w:{attribute}"), (east_asia or name) if attribute == "eastAsia" else name)


def spacing_lines(style, *, before=None, after=None, line_height=18):
    space = style.element.get_or_add_pPr().get_or_add_spacing()
    for property_name, lines in (("before", before), ("after", after)):
        if lines is None:
            continue
        space.set(qn(f"w:{property_name}Lines"), str(round(lines * 100)))
        space.set(qn(f"w:{property_name}"), str(round(lines * line_height * 20)))


def first_line(element, chars, size_pt):
    indent = element.get_or_add_pPr().get_or_add_ind()
    indent.set(qn("w:firstLineChars"), str(round(chars * 100)))
    indent.set(qn("w:firstLine"), str(round(chars * size_pt * 20)))


def attach_numbering(paragraph, num_id, level=0):
    ppr = paragraph._p.get_or_add_pPr()
    numbering = ppr.get_or_add_numPr()
    if level is not None:
        numbering.get_or_add_ilvl().val = level
    numbering.get_or_add_numId().val = num_id


@dataclass(frozen=True)
class Level:
    format: str
    label: str
    suffix: str = "space"
    style: str | None = None
    left: int = 0
    hanging: int = 0
    size_pt: float | None = None
    bold: bool = False


class Numbering:
    def __init__(self, document):
        self.xml = document.part.numbering_part.element
        self.abstract_id = max(
            (int(n.get(qn("w:abstractNumId"))) for n in self.xml.findall(qn("w:abstractNum"))), default=-1
        )
        self.num_id = max((int(n.get(qn("w:numId"))) for n in self.xml.findall(qn("w:num"))), default=0)

    def define(self, levels, font, east_asia):
        self.abstract_id += 1
        definition = node("abstractNum", abstractNumId=self.abstract_id)
        definition.append(node("multiLevelType", val="multilevel" if len(levels) > 1 else "singleLevel"))
        # Use Word's default restart after the preceding level. Explicit lvlRestart
        # suppressed the affected labels in Word 16 for this multilevel list.
        for depth, level in enumerate(levels):
            xml = node("lvl", ilvl=depth)
            xml.extend([node("start", val=1), node("numFmt", val=level.format)])
            if level.style:
                xml.append(node("pStyle", val=level.style))
            xml.extend([node("suff", val=level.suffix), node("lvlText", val=level.label), node("lvlJc", val="left")])
            positioning = node("pPr")
            if level.suffix == "tab":
                tabs = node("tabs")
                tabs.append(node("tab", val="num", pos=level.left))
                positioning.append(tabs)
            indent = {"left": level.left}
            if level.hanging:
                indent["hanging"] = level.hanging
            else:
                indent["firstLine"] = 0
            positioning.append(node("ind", **indent))
            xml.append(positioning)
            rpr = node("rPr")
            fonts(rpr, font, east_asia)
            rpr.append(node("b", val=int(level.bold)))
            if level.size_pt is not None:
                size = round(level.size_pt * 2)
                rpr.extend([node("sz", val=size), node("szCs", val=size)])
            xml.append(rpr)
            definition.append(xml)
        self.xml.insert_element_before(definition, "w:num", "w:numIdMacAtCleanup")
        return self.abstract_id

    def instance(self, abstract_id, *, depth=0, start=None):
        self.num_id += 1
        instance = node("num", numId=self.num_id)
        instance.append(node("abstractNumId", val=abstract_id))
        if start is not None:
            override = node("lvlOverride", ilvl=depth)
            override.append(node("startOverride", val=start))
            instance.append(override)
        self.xml.insert_element_before(instance, "w:numIdMacAtCleanup")
        return self.num_id


def field(paragraph, instruction, cached, parent=None):
    def run(text=None):
        made = paragraph.add_run(text)
        if parent is not None:
            parent.append(made._r)
        return made

    run()._r.append(node("fldChar", fldCharType="begin"))
    code = node("instrText")
    code.set(qn("xml:space"), "preserve")
    code.text = f" {instruction} "
    run()._r.append(code)
    run()._r.append(node("fldChar", fldCharType="separate"))
    result = run(cached)
    run()._r.append(node("fldChar", fldCharType="end"))
    return result
