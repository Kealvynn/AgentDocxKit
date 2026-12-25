"""Source-aware delivery tests using independent edits to real packages."""

from copy import deepcopy
from pathlib import Path
from tempfile import TemporaryDirectory
from unittest import TestCase

from docx import Document
from docx.oxml.ns import qn

from agentdocxkit.audit import audit_document
from agentdocxkit.pipeline import run
from agentdocxkit.word_xml import bookmark_name, node


class TargetTests(TestCase):
    def setUp(self):
        folder = TemporaryDirectory()
        self.addCleanup(folder.cleanup)
        self.source = Path(folder.name) / "draft.md"
        self.path = self.source.with_suffix(".docx")

    def build(self, text="# One\n\nPlain"):
        self.source.write_text(text, encoding="utf8")
        result = run(self.source, output=self.path)
        self.assertEqual(result.status, 0, result.diagnostics)
        self.check()
        return Document(self.path)

    def check(self, doc=None, code=None, *, source=True):
        if doc is not None:
            doc.save(self.path)
        result = audit_document(self.path, source=self.source if source else None)
        self.assertEqual(result.status, 2 if code else 0, result.diagnostics)
        if code:
            self.assertIn(code, {d.code for d in result.diagnostics})
            return next(d for d in result.diagnostics if d.code == code)

    def test_active_footers(self):
        doc = self.build()
        ref = doc.sections[-1]._sectPr.find(qn("w:footerReference"))
        for kind in ("first", "even", "invalid"):
            with self.subTest(kind=kind):
                ref.set(qn("w:type"), kind)
                self.check(doc, "DOCX_BODY_PAGINATION")
        ref.set(qn("w:type"), "default")
        doc.add_section()
        self.check(doc)
        section = doc.sections[-1]
        section.different_first_page_header_footer = True
        self.check(doc, "DOCX_BODY_PAGINATION")
        for footer in (section.first_page_footer, section.even_page_footer):
            footer.paragraphs[0]._p.append(node("fldSimple", instr="PAGE"))
        doc.settings.odd_and_even_pages_header_footer = True
        self.check(doc)
        section.footer.is_linked_to_previous = False
        section.different_first_page_header_footer = False
        doc.settings.odd_and_even_pages_header_footer = False
        self.check(doc, "DOCX_BODY_PAGINATION")

    def test_native_reference_list_and_live_paragraph_references(self):
        doc = self.build("See [@ref:b] [@ref:a].\n\n::: references\n- {#ref:a} First\n- {#ref:b} Second\n:::")
        self.assertEqual([p.text for p in doc.paragraphs[-2:]], ["First", "Second"])
        codes = doc.element.xpath("//w:instrText")
        self.assertEqual([c.text.split()[2:] for c in codes], [[r"\r", r"\h"]] * 2)
        number = doc.part.numbering_part.element
        label = number.xpath("//w:lvlText[@w:val='[%1]']")[0]
        label.set(qn("w:val"), "%1.")
        self.check(doc, "DOCX_REFERENCE_NUMBERING")
        label.set(qn("w:val"), "[%1]")
        restart = number.xpath("//w:startOverride")[0]
        restart.set(qn("w:val"), "3")
        self.check(doc, "DOCX_REFERENCE_NUMBERING")
        restart.set(qn("w:val"), "1")
        codes[0].text = codes[0].text.replace(r"\r", "")
        self.check(doc, "DOCX_REFERENCE_NUMBERING")
        codes[0].text = codes[0].text.replace(r"\h", r"\r \h")
        self.check(doc)
        prop = doc.paragraphs[-1]._p.pPr
        prop.remove(prop.numPr)
        self.check(doc, "DOCX_REFERENCE_NUMBERING")

    def test_visible_equation_bookmarks_follow_numbered_formulas_only(self):
        doc = self.build(
            'See [@eq:last].\n\n$$\na\n$$\n\n$$\nb\n$$\n\n{: number=false }\n\n$$\nc\n$$\n\n{: id="eq:last" }'
        )
        self.assertEqual(
            doc.element.xpath("//w:bookmarkStart[not(starts-with(@w:name,'_'))]/@w:name"), ["公式1", "公式2"]
        )
        self.assertIn(r" REF 公式2 \h ", doc.element.xpath("//w:instrText/text()"))
        mark = doc.element.xpath("//w:bookmarkStart[@w:name='公式1']")[0]
        mark.set(qn("w:name"), "_hidden")
        self.check(doc, "DOCX_SOURCE_BOOKMARK_MISSING")

    def test_swapped_targets(self):
        doc = self.build(
            "See [@code:a] [@code:b] [@code:a].\n\n"
            + "".join(f'~~~text\n{k}\n~~~\n\n{{: id="code:{k}", caption="{k}" }}\n\n' for k in "ab")
        )
        a, b = [bookmark_name("code:" + k) for k in "ab"]
        marks = {x.get(qn("w:name")): x for x in doc.element.xpath("//w:bookmarkStart")}
        marks[a].set(qn("w:name"), b)
        marks[b].set(qn("w:name"), a)
        self.check(doc, "DOCX_SOURCE_SEQUENCE_TARGET")

    def test_links_and_heading_binding(self):
        doc = self.build("# One\n\n# Two\n\n[go](#two) [go](#two) [site](https://example.org/)")
        first, second = [
            p._p.xpath("./w:bookmarkStart[starts-with(@w:name,'_ADK')]/@w:name")[-1]
            for p in doc.paragraphs
            if p.style.name == "Heading 1"
        ]
        link = doc.element.xpath("//w:hyperlink")[0]
        link.set(qn("w:anchor"), first)
        self.check(doc, "DOCX_SOURCE_LINK_TARGET")
        del link.attrib[qn("w:anchor")]
        self.check(doc, "DOCX_LINK_MISSING", source=False)
        link.set(qn("w:anchor"), second)
        marks = {x.get(qn("w:name")): x for x in doc.element.xpath("//w:bookmarkStart")}
        marks[first].set(qn("w:name"), second)
        marks[second].set(qn("w:name"), first)
        self.check(doc, "DOCX_SOURCE_HEADING_TARGET")

    def test_empty_destination_is_rejected_before_render(self):
        self.source.write_text("[text]()", encoding="utf8")
        result = run(self.source, output=self.path)
        self.assertEqual(result.status, 2)
        self.assertIn("LINK_INVALID", {d.code for d in result.diagnostics})
        self.assertFalse(self.path.exists())

    def test_word_external_fragment_is_not_a_local_bookmark(self):
        doc = self.build("[web](https://example.org/#part)")
        link = doc.element.xpath("//w:hyperlink")[0]
        original = doc.part.rels[link.get(qn("r:id"))]
        rid = doc.part.relate_to("https://example.org/", original.reltype, is_external=True)
        link.set(qn("r:id"), rid)
        link.set(qn("w:anchor"), "part")
        self.check(doc)
        link.set(qn("w:anchor"), "different")
        self.check(doc, "DOCX_SOURCE_LINK_TARGET")

    def test_field_cache_cannot_replace_text(self):
        doc = self.build()
        p = doc.paragraphs[-1]._p
        run_node = p.find(qn("w:r"))
        simple = node("fldSimple", instr='HYPERLINK "https://example.org/"')
        p.replace(run_node, simple)
        simple.append(run_node)
        issue = self.check(doc, "DOCX_SOURCE_LINK_TARGET")
        self.assertIn("HYPERLINK", issue.message)
        self.assertIn("/word/document.xml", issue.message)
        self.assertEqual(issue.location.line, 3)
        p.remove(simple)
        end = p.find(qn("w:bookmarkEnd"))
        for kind in ["begin", "separate", "end"]:
            r = node("r")
            r.append(node("fldChar", fldCharType=kind))
            end.addprevious(r)
            if kind == "begin":
                r = node("r")
                instr = node("instrText")
                instr.text = ' INCLUDETEXT "unopened.docx" '
                r.append(instr)
                end.addprevious(r)
            if kind == "separate":
                end.addprevious(run_node)
        issue = self.check(doc, "DOCX_FIELD_UNEXPECTED")
        self.assertIn("INCLUDETEXT", issue.message)
        self.assertEqual(issue.location.line, 3)

    def test_toc_must_be_in_front_matter(self):
        doc = self.build("# One\n\n# Two")
        toc = next(p._p for p in doc.paragraphs if p._p.xpath(".//w:instrText[contains(.,'TOC')]"))
        doc.sections[0].footer._element.append(toc)
        self.check(doc, "DOCX_TOC_MISSING")
        doc.sections[0].header._element.append(toc)
        self.check(doc, "DOCX_TOC_MISSING")
        doc.paragraphs[-1]._p.addprevious(toc)
        self.check(doc, "DOCX_TOC_MISSING")
        toc.addnext(deepcopy(toc))
        self.check(doc, "DOCX_TOC_MISSING")

    def test_math_semantics(self):
        self.build(r"$\vec{v}$ $\left(a+b\right)$ $\sum_{i=1}^{n} x_i$" + "\n\n$$\nx^{a+b}\n$$")
        original = self.path.read_bytes()
        for path, value in (("accPr/m:chr", "^"), ("dPr/m:begChr", "["), ("naryPr/m:chr", "∫"), ("sSup/m:sup", None)):
            with self.subTest(path=path):
                self.path.write_bytes(original)
                doc = Document(self.path)
                element = doc.element.xpath("//m:" + path)[0]
                if value:
                    element.set(qn("m:val"), value)
                else:
                    element.getparent().addnext(element[-1])
                self.check(doc, "DOCX_SOURCE_CHAPTER_CONTENT")
