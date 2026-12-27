"""Import a validated single-section cover into an already rendered report."""

from colorsys import hls_to_rgb, rgb_to_hls
from copy import deepcopy
from io import BytesIO
from itertools import count

from docx import Document
from docx.enum.section import WD_SECTION
from docx.enum.style import WD_STYLE_TYPE
from docx.opc.constants import RELATIONSHIP_TYPE as RT
from docx.oxml.ns import qn
from docx.shared import Pt
from docx.text.paragraph import Paragraph
from lxml import etree

from agentdocxkit.ooxml.styles import configure_languages
from agentdocxkit.ooxml.xml import node


def _theme(doc):
    try:
        return etree.fromstring(doc.part.part_related_by(RT.THEME).blob, parser=etree.XMLParser(resolve_entities=False))
    except KeyError:
        return etree.Element("empty")


def _fonts(doc, theme):
    lang = doc.settings.element.find(qn("w:themeFontLang"))
    locale = lang.get(qn("w:eastAsia"), "") if lang is not None else ""
    script = {"zh-CN": "Hans", "zh-SG": "Hans", "zh-TW": "Hant", "zh-HK": "Hant", "ja-JP": "Jpan", "ko-KR": "Hang"}.get(
        locale
    )
    fonts = {}
    for family in ("major", "minor"):
        group = theme.find(".//" + qn("a:" + family + "Font"))
        if group is None:
            continue
        for suffix, tag in (("Ascii", "latin"), ("HAnsi", "latin"), ("EastAsia", "ea"), ("Bidi", "cs")):
            face = group.find(qn("a:" + tag))
            name = face.get("typeface") if face is not None else None
            if not name and tag == "ea" and script:
                fallback = group.find(qn("a:font") + f"[@script='{script}']")
                if fallback is not None:
                    name = fallback.get("typeface")
            fonts[family + suffix] = name
    return fonts


def _colors(doc, theme):
    colors = {}
    scheme = theme.find(".//" + qn("a:clrScheme"))
    if scheme is not None:
        for entry in scheme:
            if len(entry):
                value = entry[0].get("lastClr") or entry[0].get("val")
                colors[etree.QName(entry).localname] = value
    mapping = doc.settings.element.find(qn("w:clrSchemeMapping"))
    for key, default in (("dark", "dk"), ("light", "lt")):
        for i in ("1", "2"):
            name = key + i
            colors[name] = colors.get(default + i)
    for key, alias, default in (("text", "t", "dark"), ("background", "bg", "light")):
        for i in ("1", "2"):
            slot = mapping.get(qn("w:" + alias + i), default + i) if mapping is not None else default + i
            colors[key + i] = colors.get(slot)
    colors["hyperlink"] = colors.get("hlink")
    colors["followedHyperlink"] = colors.get("folHlink")
    return colors


def _color(rgb, shade, tint):
    if len(rgb) != 6 or any(c not in "0123456789abcdefABCDEF" for c in rgb):
        raise ValueError(f"Unsupported cover theme color {rgb}")
    if not shade and not tint:
        return rgb
    h, luminance, s = rgb_to_hls(*(v / 255 for v in bytes.fromhex(rgb)))
    if shade:
        luminance *= int(shade, 16) / 255
    if tint:
        luminance = 1 - (1 - luminance) * int(tint, 16) / 255
    return "".join(f"{round(v * 255):02X}" for v in hls_to_rgb(h, luminance, s))


class _Theme:
    def __init__(self, src, dst):
        source, target = _theme(src), _theme(dst)
        self.fonts, self.target_fonts = _fonts(src, source), _fonts(dst, target)
        self.colors, self.target_colors = _colors(src, source), _colors(dst, target)

    def localize(self, el):
        if el.tag == qn("w:rFonts"):
            for attr, slot in (
                ("asciiTheme", "ascii"),
                ("hAnsiTheme", "hAnsi"),
                ("eastAsiaTheme", "eastAsia"),
                ("cstheme", "cs"),
            ):
                key = qn("w:" + attr)
                if token := el.get(key):
                    if token not in self.fonts:
                        raise ValueError(f"Cannot resolve cover theme font {token}")
                    face = self.fonts[token]
                    if face != self.target_fonts.get(token):
                        if not face:
                            raise ValueError(f"Cannot resolve cover theme font {token}")
                        el.set(qn("w:" + slot), face)
                        del el.attrib[key]
        for suffix, attr in (("Color", "val" if el.tag == qn("w:color") else "color"), ("Fill", "fill")):
            key = qn("w:theme" + suffix)
            token = el.get(key)
            if not token:
                continue
            rgb = self.colors.get(token)
            if not rgb:
                raise ValueError(f"Cannot resolve cover theme color {token}")
            if rgb != self.target_colors.get(token):
                prefix = "w:theme" if suffix == "Color" else "w:themeFill"
                shade = el.attrib.pop(qn(prefix + "Shade"), None)
                tint = el.attrib.pop(qn(prefix + "Tint"), None)
                el.set(qn("w:" + attr), _color(rgb, shade, tint))
                del el.attrib[key]


_STYLE_REFS = {
    qn("w:" + tag) for tag in ("pStyle", "rStyle", "tblStyle", "basedOn", "link", "next", "styleLink", "numStyleLink")
}
_VAL = qn("w:val")


def _definitions(root, tag):
    key = qn("w:" + tag + "Id")
    return {el.get(key): el for el in root.findall(qn("w:" + tag))}


class _Dependencies:
    """Allocate before traversing references so linked styles and lists may form cycles."""

    def __init__(self, src, dst):
        self.theme = _Theme(src, dst)
        self.styles = dst.styles.element
        self.numbering = dst.part.numbering_part.element
        nums = next(
            (rel.target_part.element for rel in src.part.rels.values() if rel.reltype == RT.NUMBERING),
            node("numbering"),
        )
        self.source = {
            "style": _definitions(src.styles.element, "style"),
            "num": _definitions(nums, "num"),
            "abstractNum": _definitions(nums, "abstractNum"),
        }
        self.ids: dict[tuple[str, str], str] = {}
        self.pending: list = []
        self.counters = {
            tag: count(max(map(int, _definitions(self.numbering, tag)), default=0) + 1)
            for tag in ("num", "abstractNum")
        }
        self.taken = {s.casefold() for style in dst.styles for s in (style.style_id, style.name) if s}
        self.names = count(1)
        defaults = node("style", type="paragraph")
        for tag in ("pPr", "rPr"):
            for prop in src.styles.element.xpath(f"./w:docDefaults/w:{tag}Default/w:{tag}"):
                defaults.append(deepcopy(prop))
        self.defaults = defaults

        self.para = src.styles.default(WD_STYLE_TYPE.PARAGRAPH)
        self.table = src.styles.default(WD_STYLE_TYPE.TABLE)

    def story(self, root):
        for p in root.iter(qn("w:p")):
            if not p.style and self.para is not None:
                p.style = self.para.style_id
        for t in root.iter(qn("w:tbl")):
            if t.find(qn("w:tblPr")) is None:
                t.insert(0, node("tblPr"))
            if self.table is not None and t.tblPr.find(qn("w:tblStyle")) is None:
                t.tblPr.insert(0, node("tblStyle", val=self.table.style_id))
        self.rewrite(root)

    def style(self, el):
        while True:
            name = f"CoverStyle{next(self.names)}"
            if name.casefold() not in self.taken:
                break
        el.set(qn("w:styleId"), name)
        el.attrib.pop(qn("w:default"), None)
        el.set(qn("w:customStyle"), "1")
        for child in list(el):
            if child.tag in (qn("w:name"), qn("w:aliases")):
                el.remove(child)
        el.insert(0, node("name", val=name))
        self.styles.append(el)
        return name

    def bind(self, kind, old):
        if (kind, old) in self.ids:
            return self.ids[kind, old]
        if old not in self.source[kind]:
            raise ValueError(f"Missing cover dependency {kind} {old}")
        el = deepcopy(self.source[kind][old])
        if kind == "style":
            new = self.style(el)
        else:
            new = str(next(self.counters[kind]))
            el.set(qn("w:" + kind + "Id"), new)
            if kind == "abstractNum":
                for child in list(el):
                    if child.tag in (qn("w:nsid"), qn("w:tmpl")):
                        el.remove(child)
                self.numbering.insert_element_before(el, "w:num", "w:numIdMacAtCleanup")
            else:
                self.numbering.insert_element_before(el, "w:numIdMacAtCleanup")
        self.ids[kind, old] = new
        self.pending.append(el)
        return new

    def rewrite(self, root):
        for el in root.iter():
            if el.tag in _STYLE_REFS:
                el.set(_VAL, self.bind("style", el.get(_VAL)))
            elif el.tag == qn("w:numId") and el.get(_VAL) != "0":
                el.set(_VAL, self.bind("num", el.get(_VAL)))
            elif el.tag == qn("w:abstractNumId"):
                el.set(_VAL, self.bind("abstractNum", el.get(_VAL)))
            elif el.tag == qn("w:lvlPicBulletId"):
                raise ValueError("Picture bullets are unsupported on covers")
            elif el.tag == qn("w:outlineLvl"):
                el.set(_VAL, "9")
            elif el.attrib:
                self.theme.localize(el)

    def finish(self):
        base = None
        while self.pending:
            el = self.pending.pop()
            self.rewrite(el)
            if el.tag == qn("w:style") and el.get(qn("w:type")) == "paragraph" and el.find(qn("w:basedOn")) is None:
                if base is None:
                    base = self.style(self.defaults)
                    self.rewrite(self.defaults)
                el.insert(1, node("basedOn", val=base))


def _next_id(dst, tag, attr):
    return count(
        1
        + max(
            (
                int(e.get(attr))
                for part in dst.part.package.parts
                if hasattr(part, "element")
                for e in part.element.iter(qn(tag))
            ),
            default=0,
        )
    )


def _bookmarks(root, marks, names):
    opened: dict[str, str] = {}
    for mark in root.iter(qn("w:bookmarkStart"), qn("w:bookmarkEnd")):
        old = mark.get(qn("w:id"))
        if not old:
            raise ValueError("Missing cover bookmark ID")
        if mark.tag == qn("w:bookmarkStart"):
            if old in opened:
                raise ValueError("Duplicate cover bookmark start")
            number = str(next(marks))
            while f"covermark{number}" in names:
                number = str(next(marks))
            opened[old] = number
            mark.set(qn("w:name"), "CoverMark" + number)
        elif old in opened:
            number = opened.pop(old)
        else:
            raise ValueError("Missing cover bookmark start")
        mark.set(qn("w:id"), number)
    if opened:
        raise ValueError("Missing cover bookmark end")


def validate_import(src, parts, typography):
    """Exercise the same reachable dependencies without copying media or changing the snapshot."""
    target = Document()
    configure_languages(target, typography)
    deps = _Dependencies(src, target)
    for part in parts:
        root = deepcopy(src.element.body if part is src.part else part.element)
        _bookmarks(root, count(1), set())
        deps.story(root)
    deps.finish()
    return target.part._styles_part


def prepend_cover(src, dst):
    first = dst.sections[0]
    first.start_type = WD_SECTION.NEW_PAGE
    body = deepcopy(src.element.body)
    section = body[-1]
    deps = _Dependencies(src, dst)
    drawings = _next_id(dst, "wp:docPr", "id")
    pictures = _next_id(dst, "pic:cNvPr", "id")
    marks = _next_id(dst, "w:bookmarkStart", qn("w:id"))
    names = {b.get(qn("w:name"), "").casefold() for b in dst.element.iter(qn("w:bookmarkStart"))}

    def transfer(root, owner, target):
        deps.story(root)
        for drawing in root.iter(qn("wp:docPr")):
            drawing.set("id", str(next(drawings)))
        for picture in root.iter(qn("pic:cNvPr")):
            picture.set("id", str(next(pictures)))
        for image in root.iter(qn("a:blip")):
            key = qn("r:embed")
            blob = owner.related_parts[image.get(key)].blob
            image.set(key, target.get_or_add_image(BytesIO(blob))[0])
        _bookmarks(root, marks, names)

    transfer(body, src.part, dst.part)
    bindings: dict[str, str] = {}
    for kind in ("header", "footer"):
        for ref in section.findall(qn("w:" + kind + "Reference")):
            variant = ref.get(qn("w:type"))
            prefix = {"first": "first_page_", "even": "even_page_", "default": ""}[variant]
            getattr(first, prefix + kind).is_linked_to_previous = False
            rid = ref.get(qn("r:id"))
            if rid not in bindings:
                part = src.part.related_parts[rid]
                target, bindings[rid] = getattr(dst.part, "add_" + kind + "_part")()
                target.element[:] = deepcopy(list(part.element))
                transfer(target.element, part, target)
            ref.set(qn("r:id"), bindings[rid])
    deps.finish()

    # Keep the section mark off the last content paragraph, even for table-only covers.
    boundary = node("p")
    fmt = Paragraph(boundary, dst).paragraph_format
    fmt.space_before = fmt.space_after = Pt(0)
    fmt.keep_with_next = fmt.page_break_before = False
    fmt.line_spacing = Pt(1)
    boundary.get_or_add_pPr().append(section)
    dst.element.body[0:0] = [*body, boundary]
