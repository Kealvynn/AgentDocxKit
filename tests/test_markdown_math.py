import unittest
from pathlib import Path

from lxml import etree
from report_support import xpath

from agentdocxkit.ooxml.math import MathError, latex_to_omml
from agentdocxkit.source.parser import parse_manuscript


class MarkdownMathTests(unittest.TestCase):
    def test_literal_dollars_and_custom_tokens_inside_code(self):
        text = r"Price \$12, `$x$ [@ref:raw]` and $\frac{1}{x}$."
        source, errors = parse_manuscript(Path("file.md"), text)
        self.assertEqual(errors, [])
        spans = source.blocks[0].content
        self.assertEqual([span.kind for span in spans], ["text", "code", "text", "math", "text"])
        self.assertEqual(spans[0].text, "Price $12, ")
        self.assertEqual(spans[3].text, r"\frac{1}{x}")

    def test_supported_native_equation_structures(self):
        math = latex_to_omml(r"\mathbf{\alpha}_i = \left.\sqrt[3]{x}\right| + \frac{1}{m}\sum_{i=1}^N x_i")
        parsed = etree.fromstring(etree.tostring(math))
        for tag in ("rad", "f", "sSub", "nary", "d"):
            self.assertTrue(xpath(parsed, f"//m:{tag}"))
        self.assertEqual(xpath(parsed, "//m:rad/m:deg//m:t/text()"), ["3"])
        self.assertEqual(xpath(parsed, "//m:begChr/@m:val"), [""])
        self.assertIn("α", xpath(parsed, "//m:t/text()"))

    def test_invalid_latex_is_rejected(self):
        for value in ("", r"\begin{matrix}", "x_{", r"\sqrt[]{x}", "x^1^2"):
            with self.subTest(value=value), self.assertRaises(MathError):
                latex_to_omml(value)

    def test_escaped_latex_punctuation_in_text_mode(self):
        math = latex_to_omml(r"\text{\{price: \$5\}}")
        self.assertEqual(xpath(math, "//m:t/text()"), ["{price: $5}"])

    def test_roman_math_is_not_literal_text(self):
        math = latex_to_omml(r"\mathrm{\alpha}+\mathrm{CO_2}+\text{CO_2}")
        self.assertEqual(xpath(math, "./m:r[m:t='α']/m:rPr/m:sty/@m:val"), ["p"])
        self.assertEqual(xpath(math, "./m:sSub/m:e//m:t/text()"), ["O"])
        self.assertEqual(xpath(math, "./m:sSub/m:sub//m:t/text()"), ["2"])
        self.assertEqual(xpath(math, "./m:r[last()]/m:t/text()"), ["CO_2"])
        with self.assertRaises(MathError):
            latex_to_omml(r"\mathrm{\unsupported}")

    def test_function_argument_scope(self):
        for arg in (r"x^2", r"{x^2}", r"\alpha^2"):
            with self.subTest(arg=arg):
                math = latex_to_omml(r"\sin " + arg + "+y")
                self.assertEqual(xpath(math, "./m:func/m:e/m:sSup/m:sup//m:t/text()"), ["2"])
                self.assertEqual(xpath(math, "./m:r/m:t/text()"), ["+", "y"])
        math = latex_to_omml(r"\sin(x+\cos(y+z))+b")
        self.assertEqual(xpath(math, "./m:func/m:e//m:func/m:fName//m:t/text()"), ["cos"])
        self.assertEqual(xpath(math, "./m:r/m:t/text()"), ["+", "b"])
        with self.assertRaises(MathError):
            latex_to_omml(r"\sin(x+y")

    def test_nary_delimiters_and_outer_operators(self):
        for command in (r"\sum_{i=1}^n", r"\int_0^1"):
            with self.subTest(command=command):
                math = latex_to_omml(command + r" (a_i+[b_i-c])+d")
                self.assertEqual(xpath(math, "./m:nary/m:e//m:sSub/m:sub//m:t/text()"), ["i", "i"])
                self.assertEqual(xpath(math, "./m:nary/m:e//m:t[.='c']/text()"), ["c"])
                self.assertEqual(xpath(math, "./m:r/m:t/text()"), ["+", "d"])
        math = latex_to_omml(r"\sin(\sum_i x_i)+y")
        self.assertEqual(xpath(math, "./m:func/m:e//m:nary/m:e/m:sSub/m:e//m:t/text()"), ["x"])

    def test_multiline_command_requires_separate_blocks(self):
        with self.assertRaisesRegex(MathError, "拆分"):
            latex_to_omml(r"a=b\\c=d")
