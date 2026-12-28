"""Validate an external cover from a single immutable input snapshot."""

from dataclasses import dataclass, replace
from hashlib import sha256
from io import BytesIO
from pathlib import Path
from zipfile import BadZipFile
from zlib import error as ZlibError

from docx import Document
from docx.document import Document as WordDocument
from docx.enum.style import WD_STYLE_TYPE
from docx.exceptions import InvalidXmlError
from docx.oxml.ns import qn
from lxml.etree import LxmlError, QName

from agentdocxkit.diagnostics import Diagnostic, Location
from agentdocxkit.domain.layout import Typography
from agentdocxkit.ooxml.cover_import import validate_import
from agentdocxkit.ooxml.package import inspect_attributes, inspect_relationships, inspect_tables, section_references


@dataclass(frozen=True)
class PreparedDocxCover:
    path: Path
    digest: str
    document: WordDocument


def prepare_docx_cover(path: Path, diagnostics: list[Diagnostic], typography: Typography) -> PreparedDocxCover | None:
    location = Location(path)

    def read_failure(error: Exception) -> None:
        diagnostics.append(
            Diagnostic(
                location,
                f"Cannot read cover: {error}",
                "COVER_DOCX_READ_FAILED",
                "Check the path or save as DOCX in Word",
            )
        )

    try:
        if path.suffix.lower() != ".docx":
            raise ValueError("Expected a .docx file")
        data = path.read_bytes()
        document = Document(BytesIO(data))
        if document.element.body is None:
            raise InvalidXmlError("Missing w:body element")
    except (
        OSError,
        BadZipFile,
        InvalidXmlError,
        LxmlError,
        ZlibError,
        EOFError,
        ValueError,
        KeyError,
        RuntimeError,
        AttributeError,
        IndexError,
        TypeError,
        NotImplementedError,
    ) as error:
        read_failure(error)
        return None

    # Styles, settings and related parts may only be decoded on first use.
    try:
        parts = [document.part]
        issues = list(_inspect(document, location, parts))
        if not issues:
            try:
                imported = validate_import(document, parts, typography)
                issues.extend(inspect_attributes(imported, location))
            except ValueError as error:
                issues.append(
                    Diagnostic(
                        location,
                        f"Cannot import cover: {error}",
                        "COVER_DOCX_UNSUPPORTED",
                        "Repair style or numbering dependencies, restore bookmarks or replace picture bullets with symbols",
                    )
                )
    except (InvalidXmlError, LxmlError, KeyError, ValueError) as error:
        read_failure(error)
        return None
    if issues:
        diagnostics.extend(issues)
        return None
    return PreparedDocxCover(path, sha256(data).hexdigest(), document)


def _inspect(document, location, parts):
    if document.element.find(qn("w:background")) is not None:
        yield Diagnostic(location, "Remove the document background", "COVER_DOCX_UNSUPPORTED")
    body = document.element.body
    sections = list(body.iter(qn("w:sectPr")))
    if len(sections) != 1 or sections[0] is not body[-1]:
        yield Diagnostic(
            location, "Cover body must contain one section with section properties at the end", "COVER_DOCX_SECTION"
        )
    for section in sections:
        if section.xpath('./w:pgNumType[@w:start and @w:start!="1"]'):
            yield Diagnostic(
                location, "Custom starting page numbers are unsupported on covers", "COVER_DOCX_UNSUPPORTED"
            )
    if any("vbaProject" in part.content_type for part in document.part.package.parts):
        yield Diagnostic(location, "Save the cover as a macro-free DOCX", "COVER_DOCX_UNSUPPORTED")
    if not (any((t.text or "").strip() for t in body.iter(qn("w:t"))) or body.xpath(".//w:tbl|.//pic:pic")):
        yield Diagnostic(location, "Cover body must contain text, an image or a table", "COVER_DOCX_EMPTY")
    for section in sections:
        for name, _, rid, target in section_references(document, section):
            if target is None:
                yield Diagnostic(location, f"Invalid cover {name} reference: {rid}", "COVER_DOCX_RELATIONSHIP")
            elif target not in parts:
                parts.append(target)
    decoded: dict[object, bytes | None] = {}
    for part in parts:
        invalid = list(inspect_attributes(part, location))
        if invalid:
            yield from invalid
            continue
        _, issues = inspect_relationships(part, location, decoded)
        yield from issues
        for issue in inspect_tables(part.element.iter(qn("w:tbl")), location):
            yield replace(issue, message=f"{part.partname} {issue.message}")
        yield from inspect_cover_story(document, part, location)


_UNSUPPORTED = set(
    """
object pict altChunk hyperlink subDoc txbxContent footnoteReference endnoteReference
commentReference commentRangeStart commentRangeEnd ins del moveFrom moveTo sdt
customXml control smartTag contentPart sym
""".split()
)
_RELATION = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"


def inspect_cover_story(document, part, location, roots=None):
    roots = [part.element] if roots is None else roots
    styles = {style.style_id: style for style in document.styles}
    styles[None] = document.styles.default(WD_STYLE_TYPE.PARAGRAPH)
    defaults = document.styles.element.xpath("./w:docDefaults/w:pPrDefault/w:pPr/w:pageBreakBefore")
    default_break = bool(defaults and defaults[0].val)
    stops = document.settings.element.findall(qn("w:defaultTabStop"))
    if any(root.find(f".//{qn('w:r')}/{qn('w:tab')}") is not None for root in roots) and any(
        (stop.get(qn("w:val")) or "").lstrip("0") != "720" for stop in stops
    ):
        yield Diagnostic(location, "Cover tabs require the report default stop of 720 twips", "COVER_DOCX_UNSUPPORTED")
    unsupported = set()
    has_field = False
    for node in (n for root in roots for n in root.iter()):
        if not isinstance(node.tag, str):
            continue
        tag = QName(node).localname
        if tag in {"fldChar", "instrText", "fldSimple", "delInstrText"}:
            if not has_field:
                yield Diagnostic(location, f"Convert Word fields in {part.partname} to static text", "COVER_DOCX_FIELD")
                has_field = True
            continue
        if tag in _UNSUPPORTED or tag.endswith("Change") or tag in {"anchor", "AlternateContent", "oMath", "oMathPara"}:
            unsupported.add(tag)
        if tag == "drawing" and not node.xpath("./wp:inline/a:graphic/a:graphicData/pic:pic/pic:blipFill/a:blip"):
            unsupported.add("drawing")
        if tag == "graphicData" and node.get("uri") != "http://schemas.openxmlformats.org/drawingml/2006/picture":
            unsupported.add("graphicData")
        for key in node.attrib:
            if key.startswith(_RELATION) and not (
                (node.tag == qn("a:blip") and key == qn("r:embed"))
                or (tag in {"headerReference", "footerReference"} and key == qn("r:id"))
            ):
                unsupported.add(tag)
    if unsupported:
        yield Diagnostic(
            location,
            f"Unsupported cover objects in {part.partname}: {', '.join(sorted(unsupported))}",
            "COVER_DOCX_UNSUPPORTED",
            "Use plain text, tables or inline images",
        )
    for number, p in enumerate((p for root in roots for p in root.iter(qn("w:p"))), 1):
        if p.xpath('.//w:br[@w:type="page"]') or _page_before(p, styles, default_break):
            yield Diagnostic(
                location,
                f"Remove the explicit page break or page break before paragraph {number} in {part.partname}",
                "COVER_DOCX_PAGE_BREAK",
            )


def _page_before(p, styles, default_break):
    if p.pPr is not None and p.pPr.pageBreakBefore_val is not None:
        return p.pPr.pageBreakBefore_val
    style = styles.get(p.style)
    seen = set()
    while style is not None and style.style_id not in seen:
        seen.add(style.style_id)
        if style.type != WD_STYLE_TYPE.PARAGRAPH:
            return False
        if style.paragraph_format.page_break_before is not None:
            return style.paragraph_format.page_break_before
        style = style.base_style
    return default_break
