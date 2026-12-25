"""Targeted checks for package relationships and native Word tables."""

from hashlib import sha256

from docx.opc.constants import CONTENT_TYPE as CT
from docx.opc.constants import RELATIONSHIP_TYPE as RT
from docx.oxml.ns import qn

from .diagnostics import Diagnostic
from .images import decode_image, unsupported_vector
from .word_xml import MAX_TABLE_CELLS


def section_references(document, section):
    """Resolve explicit header/footer bindings, including invalid or duplicate variants."""
    for name, kind, content in (
        ("headerReference", RT.HEADER, CT.WML_HEADER),
        ("footerReference", RT.FOOTER, CT.WML_FOOTER),
    ):
        seen = set()
        for ref in section.findall(qn("w:" + name)):
            variant = ref.get(qn("w:type"))
            rid = ref.get(qn("r:id"))
            rel = document.part.rels.get(rid)
            valid = (
                variant in {"first", "default", "even"}
                and variant not in seen
                and rel is not None
                and not rel.is_external
                and rel.reltype == kind
                and rel.target_part.content_type == content
            )
            yield name, variant, rid, rel.target_part if valid else None
            seen.add(variant)


def _positive_extent(value):
    try:
        return int(value) > 0
    except (TypeError, ValueError):
        return False


def inspect_relationships(part, location, decoded):
    images = {}
    issues = []
    for index, picture in enumerate(part.element.iter(qn("pic:pic")), 1):
        drawing = next(picture.iterancestors(qn("wp:inline"), qn("wp:anchor")), None)
        if drawing is None:
            continue
        outer = drawing.find(qn("wp:extent"))
        inner = picture.find(f"{qn('pic:spPr')}/{qn('a:xfrm')}/{qn('a:ext')}")
        if outer is None or any(
            not _positive_extent(extent.get(axis))
            for extent in (outer, inner)
            if extent is not None
            for axis in ("cx", "cy")
        ):
            issues.append(
                Diagnostic(location, f"{part.partname} 第 {index} 张图片的宽高无效", "DOCX_IMAGE_SIZE_INVALID")
            )
    for position, node in enumerate(part.element.iter(qn("a:blip"), qn("w:hyperlink")), 1):
        picture = node.tag == qn("a:blip")
        attributes = ("r:embed", "r:link") if picture else ("r:id",)
        if picture and not any(node.get(qn(key)) for key in attributes):
            issues.append(Diagnostic(location, f"{part.partname} 的图片缺少关系标识", "DOCX_IMAGE_MISSING"))
        if not picture and not any((node.get(qn(key)) or "").strip() for key in ("r:id", "w:anchor")):
            issues.append(Diagnostic(location, f"{part.partname} 的超链接缺少目标", "DOCX_LINK_MISSING"))
        for attribute in attributes:
            identifier = node.get(qn(attribute))
            if identifier is None:
                continue
            rel = part.rels.get(identifier)
            expected = RT.IMAGE if picture else RT.HYPERLINK
            if (
                rel is None
                or rel.reltype != expected
                or rel.is_external != (attribute != "r:embed")
                or not rel.target_ref.strip()
            ):
                issues.append(
                    Diagnostic(
                        location, f"{part.partname} 的 {attribute} 关系无效：{identifier}", "DOCX_RELATIONSHIP_INVALID"
                    )
                )
                continue
            if attribute == "r:embed":
                target = rel.target_part
                if unsupported_vector(target.blob):
                    issues.append(Diagnostic(location, f"无法验证 EMF/WMF：{target.partname}", "DOCX_IMAGE_UNVERIFIED"))
                    continue
                if target not in decoded:
                    data = target.blob
                    decoded[target] = (
                        sha256(data).digest()
                        if (target.content_type.startswith("image/") and decode_image(data))
                        else None
                    )
                if decoded[target] is None:
                    issues.append(
                        Diagnostic(
                            location,
                            f"{part.partname} 引用 {position} 无法解码内嵌图片 {target.partname}",
                            "DOCX_IMAGE_INVALID",
                        )
                    )
                else:
                    images[identifier] = decoded[target]
    return images, issues


def inspect_tables(tables, location):
    for index, table in enumerate(tables, 1):
        grid = table.find(qn("w:tblGrid"))
        columns = len(grid.findall(qn("w:gridCol"))) if grid is not None else 0
        if not columns or not table.tr_lst:
            yield Diagnostic(location, f"第 {index} 张表缺少列网格或行", "DOCX_TABLE_STRUCTURE")
        for row_number, row in enumerate(table.tr_lst, 1):
            # A horizontally merged cell can span several grid columns.
            if len(row.tc_lst) > MAX_TABLE_CELLS:
                yield Diagnostic(
                    location,
                    f"第 {index} 张表第 {row_number} 行超过 {MAX_TABLE_CELLS} 个单元格，请按列拆表",
                    "DOCX_TABLE_STRUCTURE",
                )
            if not row.tc_lst or any(not cell.p_lst for cell in row.tc_lst):
                yield Diagnostic(location, f"第 {index} 张表第 {row_number} 行缺少单元格或段落", "DOCX_TABLE_STRUCTURE")
            elif row.grid_before + sum(cell.grid_span for cell in row.tc_lst) + row.grid_after != columns:
                yield Diagnostic(location, f"第 {index} 张表第 {row_number} 行与列网格不符", "DOCX_TABLE_STRUCTURE")
            for flag in row.xpath("./w:trPr/w:cantSplit"):
                if flag.get(qn("w:val")) not in (None, "on", "off"):
                    yield Diagnostic(
                        location, f"第 {index} 张表第 {row_number} 行的 cantSplit 值无效", "DOCX_TABLE_SPLIT_VALUE"
                    )
