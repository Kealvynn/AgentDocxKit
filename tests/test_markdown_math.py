import unittest
from pathlib import Path

from lxml import etree
from report_support import xpath

from agentdocxkit.math import MathError, latex_to_omml
from agentdocxkit.parser import parse_manuscript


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
