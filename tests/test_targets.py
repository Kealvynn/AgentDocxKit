"""Source-aware delivery tests using independent edits to real packages."""

from copy import deepcopy
from pathlib import Path
from tempfile import TemporaryDirectory
from unittest import TestCase

from docx import Document
from docx.oxml.ns import qn

from agentdocxkit.audit import audit_document
from agentdocxkit.domain.conventions import bookmark_name
from agentdocxkit.ooxml.xml import node
from agentdocxkit.pipeline import run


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

    def test_number_switches_locks_and_bookmark_scope(self):
        self.build('See [@eq:x] [@ref:a].\n\n$$\nx\n$$\n\n{: id="eq:x" }\n\n::: references\n- {#ref:a} A\n:::')
        original = self.path.read_bytes()
        for change in ("reset", "repeat", "hide", "switch", "jump", "bib", "lock", "scope", "punctuation"):
            with self.subTest(change=change):
                self.path.write_bytes(original)
                doc = Document(self.path)
                ref, bib, seq = doc.element.xpath("//w:instrText")
                expected = "DOCX_FIELD_SEMANTICS"
                if change == "jump":
                    ref.text = ref.text.replace(r"\h", "")
                elif change == "bib":
                    bib.text = bib.text.replace(r"\h", "")
                elif change == "switch":
                    ref.text += r"\p"
                elif change == "lock":
                    doc.element.xpath("//w:fldChar[@w:fldCharType='begin']")[-1].set(qn("w:fldLock"), "true")
                elif change in ("scope", "punctuation"):
                    expected = "DOCX_SOURCE_SEQUENCE_TARGET"
                    mark = doc.element.xpath("//w:bookmarkStart[@w:name='公式1']")[0]
                    if change == "scope":
                        mark.getparent().insert(1, mark)
                    else:
                        mark.getnext().addnext(mark)
                else:
                    seq.text += {"reset": r"\r 8", "repeat": r"\c", "hide": r"\h"}[change]
                self.check(doc, expected)

    def test_split_instructions_simple_fields_and_format_switches(self):
        doc = self.build('See [@eq:x].\n\n$$\nx\n$$\n\n{: id="eq:x" }')
        ref, seq = doc.element.xpath("//w:instrText")
        first = seq.getparent()
        seq.text = " SE"
        run = node("r")
        code = node("instrText")
        code.text = r"Q 公式 \* ARABIC \* MERGEFORMAT "
        run.append(code)
        first.addnext(run)
        p = ref.getparent().getparent()
        simple = node("fldSimple", instr=ref.text + r" \* CHARFORMAT", fldLock="off")
        start = ref.getparent().getprevious()
        runs = list(p)[p.index(start) : p.index(start) + 5]
        start.addprevious(simple)
        for r in runs:
            p.remove(r)
        simple.append(runs[3])
        self.check(doc)
        simple.set(qn("w:fldLock"), "1")
        self.check(doc, "DOCX_FIELD_SEMANTICS")

    def test_toc_instruction_and_cached_equation_scope(self):
        doc = self.build("# Test $x^2$\n\n# Next")
        toc = next(p for p in doc.paragraphs if p.text == "…")
        instr = toc._p.xpath(".//w:instrText")[0]
        original = instr.text
        instr.text = original.replace("1-2", "1-1")
        self.check(doc, "DOCX_FIELD_SEMANTICS")
        instr.text = original
        formula = deepcopy(doc.element.xpath("//m:oMath")[0])
        toc._p.append(formula)
        self.check(doc, "DOCX_SOURCE_CONTENT_OUTSIDE_CHAPTER")
        toc._p.remove(formula)
        toc.style = "TOC 1"
        cache = next(r for r in toc.runs if r.text == "…")
        cache.text = "一、 Test "
        cache._r.addnext(formula)
        page = node("r")
        page.append(node("tab"))
        digits = node("t")
        digits.text = "1"
        page.append(digits)
        formula.addnext(page)
        next_entry = toc.insert_paragraph_before("二、 Next\t2", style="TOC 1")
        toc._p.addnext(next_entry._p)
        next_entry._p.append(toc._p[-1])
        self.check(doc)
        self.assertEqual(audit_document(self.path).evidence["objects"]["equations"], 1)
        formula.find(".//" + qn("m:t")).text = "z"
        self.check(doc, "DOCX_TOC_ENTRY")

    def test_numbering_styles_overrides_and_restarts(self):
        doc = self.build(
            "# A\n\n1. first\n\n   continued\n\n   3. child\n   4. other\n2. second\n\n# B\n\n1. last\n\n# C\n\n{: number=false }"
        )
        original = self.path.read_bytes()
        for change in (
            "template",
            "restart",
            "missing",
            "level",
            "group",
            "continued",
            "disabled",
            "start",
            "override",
        ):
            with self.subTest(change=change):
                self.path.write_bytes(original)
                doc = Document(self.path)
                paras = {p.text: p._p for p in doc.paragraphs}
                numbering = doc.part.numbering_part.element
                label = numbering.xpath("//w:lvlText[@w:val='%1、']")[0]
                first = paras["first"].pPr.numPr
                if change == "template":
                    label.set(qn("w:val"), "错误%1、")
                elif change == "restart":
                    label.addprevious(node("lvlRestart", val=0))
                elif change == "missing":
                    first.getparent().remove(first)
                elif change == "level":
                    paras["child"].pPr.numPr.ilvl.val = 0
                elif change == "group":
                    paras["last"].pPr.numPr.numId.val = first.numId.val
                elif change == "continued":
                    paras["continued"].pPr.append(deepcopy(first))
                elif change == "disabled":
                    paras["C"].pPr.numPr.numId.val = paras["A"].pPr.numPr.numId.val
                elif change == "start":
                    numbering.xpath("//w:startOverride[@w:val='3']")[0].set(qn("w:val"), "1")
                else:
                    start = numbering.xpath("//w:startOverride")[0]
                    start.getparent().remove(start)
                issue = self.check(doc, "DOCX_SOURCE_NUMBERING")
                self.assertEqual(issue.location.path, self.source.resolve())
                self.assertIsNotNone(issue.location.line)

    def test_effective_reference_level_from_style(self):
        doc = self.build("::: references\n- {#ref:a} First\n- {#ref:b} Second\n:::")
        p = doc.paragraphs[-1]
        p.style.element.get_or_add_pPr().append(p._p.pPr.numPr)
        self.check(doc)
        root = doc.part.numbering_part.element
        override = root.xpath("//w:startOverride")[0].getparent()
        level = deepcopy(root.xpath("//w:lvl[w:lvlText/@w:val='[%1]']")[0])
        override.append(level)
        self.check(doc)
        level.find(qn("w:lvlText")).set(qn("w:val"), "%1.")
        self.check(doc, "DOCX_REFERENCE_NUMBERING")

    def test_code_candidate_is_chinese(self):
        self.build('~~~python\nx = 1\n~~~\n\n{: id="code:x", caption="示例" }')
        self.assertEqual(audit_document(self.path).evidence["sequences"], {"代码": 1})

    def test_ordered_inline_content_and_spaces(self):
        doc = self.build("Look at $x$ and $y$. Use `a + b`.\n\n[1] [@ref:a]\n\n::: references\n- {#ref:a} Source\n:::")
        p = doc.paragraphs[0]
        p.runs[0].text = "Lo"
        p.runs[0]._r.addnext(p.add_run("ok at ")._r)
        self.check(doc)
        original = self.path.read_bytes()
        for change in ("formula", "word", "code", "ref"):
            with self.subTest(change=change):
                self.path.write_bytes(original)
                doc = Document(self.path)
                p = doc.paragraphs[0]
                if change == "formula":
                    p._p.append(p._p.xpath("./m:oMath")[1])
                elif change == "word":
                    p.runs[1].text = "okat "
                elif change == "code":
                    next(r for r in p.runs if r.text == "a + b").text = "a+b"
                else:
                    p = doc.paragraphs[1]
                    literal = p.runs[0]
                    literal.text = " [1]"
                    p._p.append(literal._r)
                self.check(doc, "DOCX_SOURCE_CHAPTER_CONTENT")

    def test_physical_merge_scope(self):
        doc = self.build("| a | b |\n|---|---|\n| X | 1 |\n| | 2 |\n| Y | 3 |\n\n{: merge_first_column=true }")
        start, end = doc.element.xpath("//w:vMerge")
        end.set(qn("w:val"), "continue")
        self.check(doc)
        end.attrib.pop(qn("w:val"))
        self.check(doc)
        for el in (start, end):
            el.getparent().remove(el)
        self.check(doc, "DOCX_SOURCE_CHAPTER_CONTENT")
        root = doc.tables[0]._tbl
        root.tr_lst[0].tc_lst[0].tcPr.append(node("hMerge", val="restart"))
        self.check(doc, "DOCX_SOURCE_CHAPTER_CONTENT")

    def test_page_geometry_and_legal_extra_section(self):
        doc = self.build()
        section = doc.sections[-1]._sectPr
        margin = section.find(qn("w:pgMar"))
        left = int(margin.get(qn("w:left")))
        margin.set(qn("w:left"), str(left + 1))
        self.check(doc)
        margin.set(qn("w:left"), str(left + 30))
        self.check(doc, "DOCX_BODY_PAGE_SETUP")
        margin.set(qn("w:left"), str(left))
        size = section.find(qn("w:pgSz"))
        size.set(qn("w:orient"), "landscape")
        self.check(doc, "DOCX_BODY_PAGE_SETUP")
        size.set(qn("w:orient"), "portrait")
        last = doc.add_section()
        self.check(doc)
        last._sectPr.find(qn("w:pgSz")).set(qn("w:w"), "10000")
        self.check(doc, "DOCX_BODY_PAGE_SETUP")

    def test_later_body_section_continues_page_numbers(self):
        doc = self.build("first\n\nsecond")
        final = doc.sections[0]._sectPr
        doc.paragraphs[0]._p.get_or_add_pPr().append(deepcopy(final))
        page = final.find(qn("w:pgNumType"))
        final.remove(page)
        self.check(doc)
        page.set(qn("w:start"), "42")
        final.insert_element_before(page, "w:cols", "w:docGrid")
        self.check(doc, "DOCX_BODY_PAGINATION")
