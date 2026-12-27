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
from agentdocxkit.ooxml.package import inspect_relationships, inspect_tables, section_references


@dataclass(frozen=True)
class PreparedDocxCover:
    path: Path
    digest: str
    document: WordDocument


def prepare_docx_cover(path: Path, diagnostics: list[Diagnostic], typography: Typography) -> PreparedDocxCover | None:
    location = Location(path)
    try:
        if path.suffix.lower() != ".docx":
            raise ValueError("须使用 .docx 文件")
        data = path.read_bytes()
        document = Document(BytesIO(data))
        parts = [document.part]
        issues = list(_inspect(document, location, parts))
        if not issues:
            try:
                validate_import(document, parts, typography)
            except ValueError as error:
                issues.append(
                    Diagnostic(
                        location,
                        f"无法导入封面：{error}",
                        "COVER_DOCX_UNSUPPORTED",
                        "请修复样式或编号依赖、补齐书签或将图片项目符号改为普通符号",
                    )
                )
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
        diagnostics.append(
            Diagnostic(
                location, f"无法读取封面：{error}", "COVER_DOCX_READ_FAILED", "请检查路径或在 Word 中另存为 DOCX"
            )
        )
        return None
    if issues:
        diagnostics.extend(issues)
        return None
    return PreparedDocxCover(path, sha256(data).hexdigest(), document)


def _inspect(document, location, parts):
    body = document.element.body
    sections = list(body.iter(qn("w:sectPr")))
    if len(sections) != 1 or sections[0] is not body[-1]:
        yield Diagnostic(location, "封面须只有一个节且节属性位于文末", "COVER_DOCX_SECTION")
    for section in sections:
        if section.xpath('./w:pgNumType[@w:start and @w:start!="1"]'):
            yield Diagnostic(location, "封面不支持特殊起始页码", "COVER_DOCX_UNSUPPORTED")
    if any("vbaProject" in part.content_type for part in document.part.package.parts):
        yield Diagnostic(location, "封面包含宏，请另存为无宏 DOCX", "COVER_DOCX_UNSUPPORTED")
    if not (any((t.text or "").strip() for t in body.iter(qn("w:t"))) or body.xpath(".//w:tbl|.//pic:pic")):
        yield Diagnostic(location, "封面须包含文字、图片或表格", "COVER_DOCX_EMPTY")
    for section in sections:
        for name, _, rid, target in section_references(document, section):
            if target is None:
                yield Diagnostic(location, f"封面 {name} 引用无效：{rid}", "COVER_DOCX_RELATIONSHIP")
            elif target not in parts:
                parts.append(target)
    decoded: dict[object, bytes | None] = {}
    for part in parts:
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
    unsupported = set()
    has_field = False
    for node in (n for root in roots for n in root.iter()):
        if not isinstance(node.tag, str):
            continue
        tag = QName(node).localname
        if tag in {"fldChar", "instrText", "fldSimple", "delInstrText"}:
            if not has_field:
                yield Diagnostic(location, f"{part.partname} 含 Word 域，请转换为静态文字", "COVER_DOCX_FIELD")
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
            f"{part.partname} 含不支持的封面对象：{', '.join(sorted(unsupported))}",
            "COVER_DOCX_UNSUPPORTED",
            "请改为普通文字、表格或内嵌图片",
        )
    for number, p in enumerate((p for root in roots for p in root.iter(qn("w:p"))), 1):
        if p.xpath('.//w:br[@w:type="page"]') or _page_before(p, styles):
            yield Diagnostic(
                location, f"{part.partname} 第 {number} 段含显式分页，请取消分页或段前分页", "COVER_DOCX_PAGE_BREAK"
            )


def _page_before(p, styles):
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
    return False
