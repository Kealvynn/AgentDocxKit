"""Synthetic Word comparison. Pass --build to exercise the production importer."""

import sys
from copy import deepcopy
from dataclasses import replace
from io import BytesIO
from pathlib import Path
from shutil import copytree

from docx import Document
from docx.enum.dml import MSO_THEME_COLOR
from docx.enum.section import WD_SECTION
from docx.opc.constants import RELATIONSHIP_TYPE as RT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Mm, Pt
from PIL import Image, ImageDraw

from agentdocxkit.pipeline import run
from agentdocxkit.preparation.document import prepare
from agentdocxkit.rendering.document import _Renderer

out = Path(sys.argv[1]).resolve()
out.mkdir(parents=True)
result, ready = prepare(Path("skills/agentdocxkit/assets/course-report/report.toml"))
assert ready, result
base = _Renderer(replace(ready, cover=None)).build()
base.save(out / "base.docx")


def mark(color):
    im = Image.new("RGB", (180, 180), "white")
    draw = ImageDraw.Draw(im)
    draw.ellipse((8, 8, 172, 172), outline=color, width=12)
    draw.polygon([(90, 34), (36, 130), (144, 130)], fill=color)
    buf = BytesIO()
    im.save(buf, format="PNG")
    return buf


def source(case):
    d = Document()
    from agentdocxkit.ooxml.styles import _set_compatibility, _set_languages

    _set_compatibility(d)
    _set_languages(d, ready.profile.typography)
    s = d.sections[0]
    s.page_width = Mm(190)
    s.page_height = Mm(260)
    s.top_margin = s.bottom_margin = Mm(20)
    if case in ("full", "drift"):
        s.different_first_page_header_footer = True
        d.settings.odd_and_even_pages_header_footer = True
        s.header.paragraphs[0].text = "DEFAULT"
        s.even_page_header.paragraphs[0].text = "EVEN"
        h = s.first_page_header.paragraphs[0]
        h.add_run().add_picture(mark("teal"), width=Mm(7))
        h.add_run("   LAB    /    2026")
        s.footer.paragraphs[0].text = "DEFAULT FOOTER"
        s.first_page_footer.paragraphs[0].text = "COVER ONLY"
        p = d.add_paragraph()
        p.alignment = 1
        p.paragraph_format.space_before = Pt(60)
        p.add_run().add_picture(mark("navy"), width=Mm(28))
        p = d.add_paragraph()
        p.alignment = 1
        r = p.add_run("信号处理实验报告")
        r.font.name = "Arial"
        r._r.rPr.rFonts.set(qn("w:eastAsia"), "宋体")
        r.font.size = Pt(24)
        r.font.color.theme_color = MSO_THEME_COLOR.ACCENT_1
        theme = d.part.part_related_by(RT.THEME)
        from lxml import etree

        root = etree.fromstring(theme.blob)
        root.find(".//" + qn("a:accent1"))[0].set("val", "A32244")
        theme._blob = etree.tostring(root)
    if case in ("full", "drift", "table"):
        t = d.add_table(2, 2, style="Table Grid")
        t.cell(0, 0).merge(t.cell(0, 1)).text = "COURSE PROJECT"
        t.cell(1, 0).text = "Student"
        t.cell(1, 1).text = "Sample 001"
    elif case == "image":
        d.add_picture(mark("navy"), width=Mm(20))
    else:
        p = d.add_paragraph("LAST LINE")
        p.paragraph_format.space_before = Pt(594 if case == "tight" else 100)
        p.paragraph_format.line_spacing = Pt(24)
        if case == "overflow":
            for _ in range(40):
                d.add_paragraph("Extra line")
    return d


def prepend(src, dst, case):
    first = dst.sections[0]
    first.start_type = WD_SECTION.NEW_PAGE
    sp = deepcopy(src.sections[0]._sectPr)
    styles = {
        "Normal",
        "Header",
        "Footer",
        "HeaderChar",
        "FooterChar",
        "TableGrid",
        "TableNormal",
        "DefaultParagraphFont",
    }
    for st in src.styles.element.xpath("./w:style"):
        sid = st.get(qn("w:styleId"))
        if sid not in styles:
            continue
        new = deepcopy(st)
        new.set(qn("w:styleId"), "Probe" + sid)
        new.attrib.pop(qn("w:default"), None)
        new.find(qn("w:name")).set(qn("w:val"), "Probe " + sid)
        for tag in ["basedOn", "link", "next"]:
            el = new.find(qn("w:" + tag))
            if el is not None and el.get(qn("w:val")) in styles:
                el.set(qn("w:val"), "Probe" + el.get(qn("w:val")))
        dst.styles.element.append(new)

    def transfer(root, owner, target):
        for p in root.iter(qn("w:p")):
            p.style = "Probe" + (p.style or "Normal")
        for t in root.iter(qn("w:tbl")):
            t.tblPr.find(qn("w:tblStyle")).set(qn("w:val"), "ProbeTableGrid")
        for image in root.iter(qn("a:blip")):
            key = qn("r:embed")
            blob = owner.related_parts[image.get(key)].blob
            image.set(key, target.get_or_add_image(BytesIO(blob))[0])

    # These synthetic fixtures have at most one drawing in each story.
    for ref in [*sp.xpath("./w:headerReference"), *sp.xpath("./w:footerReference")]:
        key = qn("r:id")
        part = src.part.related_parts[ref.get(key)]
        kind = "header" if ref.tag == qn("w:headerReference") else "footer"
        name = {"first": "first_page_", "even": "even_page_", "default": ""}[ref.get(qn("w:type"))] + kind
        getattr(first, name).is_linked_to_previous = False
        newpart, rid = getattr(dst.part, "add_" + kind + "_part")()
        newpart.element[:] = deepcopy(list(part.element))
        for node in newpart.element.iter(qn("wp:docPr")):
            node.set("id", "101")
        transfer(newpart.element, part, newpart)
        ref.set(key, rid)
    blocks = deepcopy(list(src.element.body)[:-1])
    for b in blocks:
        for node in b.iter(qn("wp:docPr")):
            node.set("id", "100")
        transfer(b, src.part, dst.part)
        if case == "full":
            for c in b.iter(qn("w:color")):
                if c.get(qn("w:themeColor")) == "accent1":
                    del c.attrib[qn("w:themeColor")]
                    c.set(qn("w:val"), "A32244")
    # A dedicated boundary prevents the next abstract shifting down by 6 pt.
    p = OxmlElement("w:p")
    blocks.append(p)
    from docx.text.paragraph import Paragraph

    fmt = Paragraph(p, dst).paragraph_format
    fmt.space_before = fmt.space_after = Pt(0)
    fmt.line_spacing = Pt(1)
    blocks[-1].get_or_add_pPr().append(sp)
    dst.element.body[0:0] = blocks


if "--build" in sys.argv:
    project = out / "report"
    copytree("skills/agentdocxkit/assets/course-report", project)
    manifest = project / "report.toml"
    template = manifest.read_text(encoding="utf8").split("[cover]")[0]

for name in ("full", "drift", "table", "image", "tight", "overflow"):
    path = out / (name + "-source.docx")
    source(name).save(path)
    if "--build" in sys.argv and name != "drift":
        entry = project / (name + ".toml")
        entry.write_text(template + f'[cover]\ndocx="../{path.name}"\n', encoding="utf8")
        built = run(entry, output=out / (name + ".docx"))
        assert built.status == 0, built.diagnostics
        continue
    doc = Document(out / "base.docx")
    prepend(Document(path), doc, name)
    doc.save(out / (name + ".docx"))
