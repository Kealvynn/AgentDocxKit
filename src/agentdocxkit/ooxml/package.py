"""Targeted checks for package relationships and native Word tables."""

import re
from hashlib import sha256

from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.opc.constants import CONTENT_TYPE as CT
from docx.opc.constants import RELATIONSHIP_TYPE as RT
from docx.oxml.ns import qn

from agentdocxkit.diagnostics import Diagnostic
from agentdocxkit.domain.conventions import MAX_TABLE_CELLS
from agentdocxkit.ooxml.images import decode_image, unsupported_vector

_SIGNED = (-2147483648, 2147483647)
_NONNEGATIVE = (0, 2147483647)
_POSITIVE = (1, 2147483647)
_NUMERIC: dict[str, dict[str, tuple[int, int]]] = {
    "ind": {
        **dict.fromkeys(
            ("left", "right", "start", "end", "leftChars", "rightChars", "startChars", "endChars"), _SIGNED
        ),
        **dict.fromkeys(("firstLine", "hanging", "firstLineChars", "hangingChars"), _NONNEGATIVE),
    },
    "spacing": {
        "line": _SIGNED,
        "before": _NONNEGATIVE,
        "after": _NONNEGATIVE,
        "beforeLines": _SIGNED,
        "afterLines": _SIGNED,
    },
    "pgNumType": {"start": _NONNEGATIVE},
    "pgSz": {"w": _POSITIVE, "h": _POSITIVE},
    "pgMar": {
        "top": _SIGNED,
        "bottom": _SIGNED,
        **dict.fromkeys(("left", "right", "header", "footer", "gutter"), _NONNEGATIVE),
    },
    "gridSpan": {"val": _POSITIVE},
    "gridBefore": {"val": _NONNEGATIVE},
    "gridAfter": {"val": _NONNEGATIVE},
    "sz": {"val": _POSITIVE},
}
_CHOICES: dict[str, dict[str, set[str]]] = {
    "spacing": {"lineRule": {"auto", "exact", "atLeast"}},
    "pgSz": {"orient": {"portrait", "landscape"}},
    "jc": {"val": {xml for value in WD_ALIGN_PARAGRAPH if (xml := WD_ALIGN_PARAGRAPH.to_xml(value))}},
}
_GRID_DEFAULTS = {"gridSpan": "1", "gridBefore": "0", "gridAfter": "0"}


def _valid_attribute(tag, key, value):
    if key in _CHOICES.get(tag, {}):
        return value in _CHOICES[tag][key]
    lo, hi = _NUMERIC[tag][key]
    return bool(re.fullmatch(r"[+-]?[0-9]{1,10}", value or "")) and lo <= int(value) <= hi


def inspect_attributes(part, location, *, repair=False):
    # Validate before python-docx descriptors coerce values. Isolate only the
    # broken property in this in-memory audit copy so other evidence survives.
    for tag in dict.fromkeys((*_NUMERIC, *_CHOICES)):
        keys = (*_NUMERIC.get(tag, {}), *_CHOICES.get(tag, {}))
        for index, element in enumerate(list(part.element.iter(qn("w:" + tag))), 1):
            if tag in ("jc", "sz") and element.getparent().tag != qn("w:pPr" if tag == "jc" else "w:rPr"):
                continue
            for key in keys:
                attr = qn("w:" + key)
                value = element.get(attr)
                if value is None and key != "val":
                    continue
                if _valid_attribute(tag, key, value):
                    continue
                style = next(element.iterancestors(qn("w:style")), None)
                context = f" style {style.get(qn('w:styleId'))}" if style is not None else ""
                yield Diagnostic(
                    location,
                    f"{part.partname}{context} invalid {tag}[{index}].{key}: {str(value)[:64]}",
                    "DOCX_ATTRIBUTE_INVALID",
                )
                if not repair:
                    continue
                if tag in _GRID_DEFAULTS:
                    element.set(attr, _GRID_DEFAULTS[tag])
                elif key == "val":
                    element.getparent().remove(element)
                else:
                    del element.attrib[attr]


def is_code_table(table, style_id):
    return bool(style_id and table.xpath("./w:tblPr/w:tblStyle/@w:val") == [style_id])


def picture_blips(root):
    for picture in root.iter(qn("pic:pic")):
        yield from picture.findall(f"{qn('pic:blipFill')}/{qn('a:blip')}")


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
        if len(list(picture_blips(picture))) != 1:
            issues.append(
                Diagnostic(
                    location,
                    f"{part.partname} image {index} requires exactly one image reference",
                    "DOCX_IMAGE_MISSING",
                )
            )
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
                Diagnostic(location, f"{part.partname} invalid dimensions for image {index}", "DOCX_IMAGE_SIZE_INVALID")
            )
    for position, node in enumerate(part.element.iter(qn("a:blip"), qn("w:hyperlink")), 1):
        picture = node.tag == qn("a:blip")
        attributes = ("r:embed", "r:link") if picture else ("r:id",)
        if picture and not any(node.get(qn(key)) for key in attributes):
            issues.append(Diagnostic(location, f"{part.partname} missing image relationship ID", "DOCX_IMAGE_MISSING"))
        if not picture and not any((node.get(qn(key)) or "").strip() for key in ("r:id", "w:anchor")):
            issues.append(Diagnostic(location, f"{part.partname} missing hyperlink target", "DOCX_LINK_MISSING"))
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
                        location,
                        f"{part.partname} invalid {attribute} relationship: {identifier}",
                        "DOCX_RELATIONSHIP_INVALID",
                    )
                )
                continue
            if attribute == "r:link":
                issues.append(
                    Diagnostic(
                        location,
                        f"{part.partname} external picture {identifier} cannot be verified",
                        "DOCX_IMAGE_UNVERIFIED",
                    )
                )
            if attribute == "r:embed":
                target = rel.target_part
                if unsupported_vector(target.blob):
                    issues.append(
                        Diagnostic(location, f"Cannot validate EMF/WMF: {target.partname}", "DOCX_IMAGE_UNVERIFIED")
                    )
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
                            f"{part.partname} reference {position} cannot decode embedded image {target.partname}",
                            "DOCX_IMAGE_INVALID",
                        )
                    )
                else:
                    images[identifier] = decoded[target]
    return images, issues


def physical_rows(table):
    """Read physical cells without expanding merged grid positions."""
    for row in table.tr_lst:
        cells = []
        for cell in row.tc_lst:
            merges = []
            for kind in ("vMerge", "hMerge"):
                merge = cell.find(f"{qn('w:tcPr')}/{qn('w:' + kind)}")
                merges.append(merge.get(qn("w:val"), "continue") if merge is not None else None)
            cells.append(((cell.grid_span, *merges), cell))
        yield row.grid_before, row.grid_after, cells


def inspect_tables(tables, location):
    for index, table in enumerate(tables, 1):
        grid = table.find(qn("w:tblGrid"))
        columns = len(grid.findall(qn("w:gridCol"))) if grid is not None else 0
        if not columns or not table.tr_lst:
            yield Diagnostic(location, f"Table {index} lacks a column grid or rows", "DOCX_TABLE_STRUCTURE")
        for row_number, row in enumerate(table.tr_lst, 1):
            # A horizontally merged cell can span several grid columns.
            if len(row.tc_lst) > MAX_TABLE_CELLS:
                yield Diagnostic(
                    location,
                    f"Table {index} row {row_number} exceeds {MAX_TABLE_CELLS} cells. Split by column.",
                    "DOCX_TABLE_STRUCTURE",
                )
            if not row.tc_lst or any(not cell.p_lst for cell in row.tc_lst):
                yield Diagnostic(
                    location, f"Table {index} row {row_number} lacks cells or paragraphs", "DOCX_TABLE_STRUCTURE"
                )
            elif row.grid_before + sum(cell.grid_span for cell in row.tc_lst) + row.grid_after != columns:
                yield Diagnostic(
                    location, f"Table {index} row {row_number} differs from the column grid", "DOCX_TABLE_STRUCTURE"
                )
            for flag in row.xpath("./w:trPr/w:cantSplit"):
                if flag.get(qn("w:val")) not in (None, "on", "off"):
                    yield Diagnostic(
                        location,
                        f"Table {index} row {row_number} has an invalid cantSplit value",
                        "DOCX_TABLE_SPLIT_VALUE",
                    )
