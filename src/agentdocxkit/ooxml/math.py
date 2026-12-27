"""Compile the supported LaTeX subset to native Word math."""

import re

from docx.oxml import OxmlElement
from docx.oxml.ns import qn

M_NS = "http://schemas.openxmlformats.org/officeDocument/2006/math"


def _m(tag):
    """Create a math element with or without an m: prefix."""
    return OxmlElement(tag if ":" in tag else "m:" + tag)


def _m_set(el, name, value):
    el.set("{%s}%s" % (M_NS, name), value)
    return el


def _m_run(text, upright=False):
    r = _m("r")
    if upright:
        r.append(_m_arg("rPr", [_m("nor")]))
    wrpr = OxmlElement("w:rPr")
    fonts = OxmlElement("w:rFonts")
    fonts.set(qn("w:ascii"), "Cambria Math")
    fonts.set(qn("w:hAnsi"), "Cambria Math")
    fonts.set(qn("w:eastAsia"), "\u5b8b\u4f53")
    wrpr.append(fonts)
    r.append(wrpr)
    t = OxmlElement("m:t")
    t.set(qn("xml:space"), "preserve")
    t.text = text
    r.append(t)
    return r


def _m_arg(tag, nodes):
    el = _m(tag)
    for node in nodes:
        el.append(node)
    return el


def _m_frac(num, den):
    f = _m("f")
    f.append(_m_arg("m:num", num))
    f.append(_m_arg("m:den", den))
    return f


def _m_ssub(base, sub):
    el = _m("sSub")
    el.append(_m_arg("m:e", base))
    el.append(_m_arg("m:sub", sub))
    return el


def _m_ssup(base, sup):
    el = _m("sSup")
    el.append(_m_arg("m:e", base))
    el.append(_m_arg("m:sup", sup))
    return el


def _m_ssubsup(base, sub, sup):
    el = _m("sSubSup")
    el.append(_m_arg("m:e", base))
    el.append(_m_arg("m:sub", sub))
    el.append(_m_arg("m:sup", sup))
    return el


def _m_nary(char, limloc, sub, sup, body):
    el = _m("nary")
    pr = _m("naryPr")
    pr.append(_m_set(_m("chr"), "val", char))
    pr.append(_m_set(_m("limLoc"), "val", limloc))
    if sub is None:
        pr.append(_m_set(_m("subHide"), "val", "1"))
    if sup is None:
        pr.append(_m_set(_m("supHide"), "val", "1"))
    el.append(pr)
    el.append(_m_arg("m:sub", sub or []))
    el.append(_m_arg("m:sup", sup or []))
    el.append(_m_arg("m:e", body))
    return el


def _m_delim(beg, end, nodes):
    el = _m("d")
    pr = _m("dPr")
    pr.append(_m_set(_m("begChr"), "val", beg))
    pr.append(_m_set(_m("endChr"), "val", end))
    el.append(pr)
    el.append(_m_arg("m:e", nodes))
    return el


def _m_acc(char, base):
    el = _m("acc")
    pr = _m("accPr")
    pr.append(_m_set(_m("chr"), "val", char))
    el.append(pr)
    el.append(_m_arg("m:e", base))
    return el


def _m_bar(base, pos="top"):
    el = _m("bar")
    pr = _m("barPr")
    pr.append(_m_set(_m("pos"), "val", pos))
    el.append(pr)
    el.append(_m_arg("m:e", base))
    return el


def _m_limlow(name, limit):
    el = _m("limLow")
    el.append(_m_arg("m:e", name))
    el.append(_m_arg("m:lim", limit))
    return el


def _m_func(name, body):
    el = _m("func")
    el.append(_m_arg("m:fName", name))
    el.append(_m_arg("m:e", body))
    return el


def _m_rad(base, degree=None):
    el = _m("rad")
    pr = _m("radPr")
    if degree is None:
        pr.append(_m_set(_m("degHide"), "val", "1"))
    el.append(pr)
    el.append(_m_arg("m:deg", degree or []))
    el.append(_m_arg("m:e", base))
    return el


_MATH_SYMBOLS = {
    # Greek letters
    "alpha": "α",
    "beta": "β",
    "gamma": "γ",
    "delta": "δ",
    "epsilon": "ϵ",
    "varepsilon": "ε",
    "zeta": "ζ",
    "eta": "η",
    "theta": "θ",
    "vartheta": "ϑ",
    "iota": "ι",
    "kappa": "κ",
    "lambda": "λ",
    "mu": "μ",
    "nu": "ν",
    "xi": "ξ",
    "pi": "π",
    "rho": "ρ",
    "sigma": "σ",
    "tau": "τ",
    "upsilon": "υ",
    "phi": "ϕ",
    "varphi": "φ",
    "chi": "χ",
    "psi": "ψ",
    "omega": "ω",
    "Gamma": "Γ",
    "Delta": "Δ",
    "Theta": "Θ",
    "Lambda": "Λ",
    "Xi": "Ξ",
    "Pi": "Π",
    "Sigma": "Σ",
    "Upsilon": "Υ",
    "Phi": "Φ",
    "Psi": "Ψ",
    "Omega": "Ω",
    # Operators and relations
    "cdot": "·",
    "times": "×",
    "div": "÷",
    "pm": "±",
    "mp": "∓",
    "ast": "∗",
    "star": "⋆",
    "circ": "∘",
    "bullet": "∙",
    "leq": "≤",
    "le": "≤",
    "geq": "≥",
    "ge": "≥",
    "neq": "≠",
    "ne": "≠",
    "approx": "≈",
    "equiv": "≡",
    "sim": "∼",
    "simeq": "≃",
    "propto": "∝",
    "ll": "≪",
    "gg": "≫",
    "subset": "⊂",
    "subseteq": "⊆",
    "supset": "⊃",
    "supseteq": "⊇",
    "in": "∈",
    "notin": "∉",
    "cup": "∪",
    "cap": "∩",
    "setminus": "∖",
    "emptyset": "∅",
    "varnothing": "∅",
    # Arrows
    "to": "→",
    "rightarrow": "→",
    "leftarrow": "←",
    "Rightarrow": "⇒",
    "Leftarrow": "⇐",
    "Leftrightarrow": "⇔",
    "mapsto": "↦",
    "uparrow": "↑",
    "downarrow": "↓",
    # Other symbols
    "infty": "∞",
    "partial": "∂",
    "nabla": "∇",
    "forall": "∀",
    "exists": "∃",
    "angle": "∠",
    "perp": "⊥",
    "parallel": "∥",
    "degree": "°",
    "ldots": "…",
    "cdots": "⋯",
    "vdots": "⋮",
    "ddots": "⋱",
    "hbar": "ℏ",
    "ell": "ℓ",
    "Re": "ℜ",
    "Im": "ℑ",
    "lVert": "‖",
    "rVert": "‖",
    "Vert": "‖",
    "vert": "|",
    "langle": "⟨",
    "rangle": "⟩",
    "lfloor": "⌊",
    "rfloor": "⌋",
    "lceil": "⌈",
    "rceil": "⌉",
}

_MATH_FUNCS = {
    "exp",
    "log",
    "ln",
    "lg",
    "sin",
    "cos",
    "tan",
    "cot",
    "sec",
    "csc",
    "arcsin",
    "arccos",
    "arctan",
    "sinh",
    "cosh",
    "tanh",
    "det",
    "dim",
    "ker",
    "deg",
    "gcd",
    "hom",
    "Pr",
    "arg",
}

_MATH_LIMITS = {
    "min": "min",
    "max": "max",
    "lim": "lim",
    "sup": "sup",
    "inf": "inf",
    "argmin": "arg min",
    "argmax": "arg max",
}

_MATH_NARY = {
    "sum": ("∑", "undOvr"),
    "prod": ("∏", "undOvr"),
    "coprod": ("∐", "undOvr"),
    "int": ("∫", "subSup"),
    "iint": ("∬", "subSup"),
    "iiint": ("∭", "subSup"),
    "oint": ("∮", "subSup"),
    "bigcup": ("⋃", "undOvr"),
    "bigcap": ("⋂", "undOvr"),
}

_MATH_ACCENTS = {
    "dot": "\u0307",
    "ddot": "\u0308",
    "hat": "\u0302",
    "widehat": "\u0302",
    "tilde": "\u0303",
    "widetilde": "\u0303",
    "vec": "\u20d7",
    "check": "\u030c",
    "acute": "\u0301",
    "grave": "\u0300",
}

# Limit blackboard bold to common symbols to avoid missing glyphs
# on systems with limited font coverage.
_MATHBB = {"R": "ℝ", "N": "ℕ", "Z": "ℤ", "Q": "ℚ", "C": "ℂ", "H": "ℍ", "E": "𝔼", "P": "ℙ"}

# At top level these tokens end the operand of a sum or integral.
_PAIRS = {"(": ")", "[": "]"}
_NARY_BREAK = {
    ")",
    "]",
    "+",
    "-",
    "=",
    "<",
    ">",
    ",",
    ";",
    "\\pm",
    "\\mp",
    "\\leq",
    "\\le",
    "\\geq",
    "\\ge",
    "\\neq",
    "\\ne",
    "\\approx",
    "\\equiv",
    "\\to",
    "\\rightarrow",
    "\\Rightarrow",
}


class MathError(ValueError):
    """Expression outside the supported LaTeX subset."""


class _Lim:
    __slots__ = ("text",)

    def __init__(self, text):
        self.text = text


class _Nary:
    __slots__ = ("char", "limloc", "sub", "sup")

    def __init__(self, char, limloc):
        self.char = char
        self.limloc = limloc
        self.sub = None
        self.sup = None


class _LatexMath:
    """Parse the LaTeX subset into OMML elements."""

    def __init__(self, source: str):
        self.src = source
        self.toks = self._tokenize(source)
        self.i = 0
        self._stop: frozenset[str] = frozenset()
        self._break: frozenset[str] = frozenset()
        self._stop_cmds: frozenset[str] = frozenset()

    # Tokenization
    @staticmethod
    def _tokenize(s):
        toks = []
        i, n = 0, len(s)
        while i < n:
            ch = s[i]
            if ch == "\\":
                j = i + 1
                if j < n and s[j].isalpha():
                    k = j
                    while k < n and s[k].isalpha():
                        k += 1
                    toks.append(("cmd", s[j:k], i, k))
                    i = k
                elif j < n:
                    toks.append(("cmd", s[j], i, j + 1))
                    i = j + 1
                else:
                    raise MathError("Trailing backslash in equation")
            elif ch in "{}_^":
                toks.append((ch, ch, i, i + 1))
                i += 1
            elif ch == "$":
                raise MathError("Unexpected $ inside equation")
            elif ch.isspace():
                i += 1
            else:
                toks.append(("char", ch, i, i + 1))
                i += 1
        return toks

    # Parsing
    def parse(self):
        nodes = self._seq()
        if self.i != len(self.toks):
            raise MathError("Unexpected trailing content: %r" % (self.toks[self.i][1],))
        if not nodes:
            raise MathError("Empty equation")
        return nodes

    def _peek(self):
        return self.toks[self.i] if self.i < len(self.toks) else (None, None, -1, -1)

    def _seq(self, stop=frozenset(), break_at=frozenset(), stop_cmds=frozenset()):
        prev = (self._stop, self._break, self._stop_cmds)
        self._stop, self._break, self._stop_cmds = stop, break_at, stop_cmds
        out = []
        try:
            while self.i < len(self.toks):
                k, v, _s, _e = self.toks[self.i]
                if k in stop:
                    break
                if k == "cmd" and v in stop_cmds:
                    break
                if k == "char" and v in break_at:
                    break
                if k == "cmd" and ("\\" + v) in break_at:
                    break
                out.extend(self._item())
        finally:
            self._stop, self._break, self._stop_cmds = prev
        return out

    def _item(self):
        k, v, _s, _e = self._peek()
        if k == "}":
            raise MathError("Unmatched closing brace }")
        if k == "{":
            base = self._arg()
        elif k == "cmd":
            self.i += 1
            base = self._cmd(v)
        elif k == "char" and self._break and v in _PAIRS:
            base = self._delimited_argument()
        elif k == "char":
            self.i += 1
            base = [_m_run(v)]
        else:
            raise MathError("Cannot parse token %r" % (v,))
        base = self._postfix(base)
        if len(base) == 1 and isinstance(base[0], _Nary):
            nary = base[0]
            body = self._seq(self._stop, _NARY_BREAK, self._stop_cmds)
            return [_m_nary(nary.char, nary.limloc, nary.sub, nary.sup, body)]
        return base

    def _delimited_argument(self):
        # Inner operators belong to the group, not the surrounding sum or function.
        opening = self._peek()[1]
        closing = _PAIRS[opening]
        self.i += 1
        nodes = self._seq(break_at=frozenset(_PAIRS.values()))
        if self._peek()[:2] != ("char", closing):
            raise MathError(f"Missing {closing} for {opening}. Group complex intervals with braces.")
        self.i += 1
        return [_m_delim(opening, closing, nodes)]

    def _function_argument(self):
        kind, value, *_ = self._peek()
        if kind == "{":
            return self._arg()
        if kind == "char" and value in _PAIRS:
            return self._delimited_argument()
        if kind not in {"char", "cmd"} or (kind == "char" and value in _NARY_BREAK):
            raise MathError("Missing function argument. Group complex arguments with braces.")
        # An unbraced atom includes its own subscript and superscript.
        return self._item()

    def _postfix(self, base):
        sub = sup = None
        while True:
            k, v, _s, _e = self._peek()
            if k == "_":
                self.i += 1
                if sub is not None:
                    raise MathError("Duplicate subscript on the same base")
                sub = self._arg()
            elif k == "^":
                self.i += 1
                if sup is not None:
                    raise MathError("Duplicate superscript on the same base")
                sup = self._arg()
            else:
                break
        if sub is None and sup is None:
            # Let _item consume the operand even when limits are absent.
            # Converting the operator here would leave the operand outside the sum.
            if len(base) == 1 and isinstance(base[0], _Nary):
                return base
            return self._resolve(base)
        return [self._attach(base, sub, sup)]

    @staticmethod
    def _resolve(nodes):
        out = []
        for node in nodes:
            if isinstance(node, _Lim):
                out.append(_m_run(node.text, upright=True))
            elif isinstance(node, _Nary):
                out.append(_m_nary(node.char, node.limloc, None, None, []))
            else:
                out.append(node)
        return out

    @staticmethod
    def _attach(base, sub, sup):
        if len(base) == 1 and isinstance(base[0], _Lim):
            name = [_m_run(base[0].text, upright=True)]
            if sub is not None:
                lower = _m_limlow(name, sub)
                return _m_ssup([lower], sup) if sup is not None else lower
            return _m_ssup(name, sup)
        if len(base) == 1 and isinstance(base[0], _Nary):
            nary = base[0]
            nary.sub, nary.sup = sub, sup
            return nary
        if sub is not None and sup is not None:
            return _m_ssubsup(base, sub, sup)
        if sub is not None:
            return _m_ssub(base, sub)
        return _m_ssup(base, sup)

    def _arg(self):
        k, v, _s, _e = self._peek()
        if k is None:
            raise MathError("Missing argument")
        if k == "{":
            self.i += 1
            nodes = self._seq(stop=frozenset({"}"}))
            if self._peek()[0] != "}":
                raise MathError("Unclosed brace")
            self.i += 1
            return nodes
        self.i += 1
        if k == "cmd":
            return self._resolve(self._cmd(v))
        if k == "char":
            return [_m_run(v)]
        raise MathError("Missing argument")

    def _raw_group(self):
        """Preserve whitespace and Unicode characters in literal text."""
        k, v, start, end = self._peek()
        if k is None:
            raise MathError("Missing argument")
        if k != "{":
            self.i += 1
            return self.src[start:end]
        depth = 0
        j = start
        while j < len(self.src):
            ch = self.src[j]
            if ch == "\\" and j + 1 < len(self.src) and self.src[j + 1] in r"\{}$%&#_":
                j += 2
                continue
            if ch == "{":
                depth += 1
            elif ch == "}":
                depth -= 1
                if depth == 0:
                    text = self.src[start + 1 : j]
                    while self.i < len(self.toks) and self.toks[self.i][2] <= j:
                        self.i += 1
                    return re.sub(r"\\([\\{}$%&#_])", r"\1", text)
            j += 1
        raise MathError("Unclosed brace")

    def _delim_char(self):
        k, v, _s, _e = self._peek()
        if k == "char":
            self.i += 1
            return "" if v == "." else v
        if k == "cmd":
            self.i += 1
            if v == ".":
                return ""
            if v == "{":
                return "{"
            if v == "}":
                return "}"
            if v == "|":
                return "‖"
            if v in _MATH_SYMBOLS:
                return _MATH_SYMBOLS[v]
            raise MathError("Unsupported delimiter \\%s after \\left or \\right" % v)
        raise MathError("Missing delimiter after \\left or \\right")

    def _cmd(self, name):
        if name in ("{", "}", "%", "&", "#", "_", "$"):
            return [_m_run(name)]
        if name == "|":
            return [_m_run("‖")]
        # Spacing
        if name in (" ", ",", "thinspace"):
            return [_m_run("\u2009")]
        if name == ";":
            return [_m_run("\u2005")]
        if name == ":":
            return [_m_run("\u205f")]
        if name == "quad":
            return [_m_run("\u2003")]
        if name == "qquad":
            return [_m_run("\u2003\u2003")]
        if name == "!":
            return []
        if name == "\\":
            raise MathError(r"Line breaks (\\) are unsupported. Please split equations into separate $$ blocks.")
        # Symbols
        if name in _MATH_SYMBOLS:
            return [_m_run(_MATH_SYMBOLS[name])]
        # Structure
        if name in ("frac", "dfrac", "tfrac"):
            num = self._arg()
            den = self._arg()
            return [_m_frac(num, den)]
        if name == "sqrt":
            degree = None
            if self._peek()[:2] == ("char", "["):
                self.i += 1
                degree = self._seq(break_at=frozenset({"]"}))
                if not degree or self._peek()[:2] != ("char", "]"):
                    raise MathError("Root index must be a nonempty expression in closed brackets")
                self.i += 1
            return [_m_rad(self._arg(), degree)]
        if name in ("text", "mbox", "operatorname"):
            return [_m_run(self._raw_group(), upright=True)]
        if name in ("mathrm", "mathbf"):
            nodes = self._arg()
            for node in nodes:
                _style_runs(node, "p" if name == "mathrm" else "b")
            return nodes
        if name == "mathbb":
            raw = self._raw_group()
            return [_m_run("".join(_MATHBB.get(c, c) for c in raw), upright=True)]
        if name in _MATH_FUNCS:
            body = self._function_argument()
            return [_m_func([_m_run(name, upright=True)], body)]
        if name in _MATH_LIMITS:
            return [_Lim(_MATH_LIMITS[name])]
        if name in _MATH_NARY:
            char, limloc = _MATH_NARY[name]
            return [_Nary(char, limloc)]
        if name in _MATH_ACCENTS:
            return [_m_acc(_MATH_ACCENTS[name], self._arg())]
        if name in ("bar", "overline"):
            return [_m_bar(self._arg(), "top")]
        if name == "underline":
            return [_m_bar(self._arg(), "bot")]
        if name == "left":
            beg = self._delim_char()
            nodes = self._seq(stop_cmds=frozenset({"right"}))
            k, v, _s, _e = self._peek()
            if k != "cmd" or v != "right":
                raise MathError("Missing \\right for \\left")
            self.i += 1
            end = self._delim_char()
            return [_m_delim(beg, end, nodes)]
        if name == "right":
            raise MathError("Missing \\left for \\right")
        raise MathError("Unsupported equation command \\%s" % name)


def _style_runs(om, style):
    """Apply plain, bold or bold italic to variables, preserving embedded text."""
    for run in om.iter(qn("m:r")):
        rpr = run.find(qn("m:rPr"))
        if rpr is None:
            rpr = _m("rPr")
            run.insert(0, rpr)
        if rpr.find(qn("m:nor")) is not None:
            if style != "p":
                run.find(qn("w:rPr")).get_or_add_b().val = True
            continue
        current = rpr.find(qn("m:sty"))
        if current is None:
            rpr.append(_m_set(_m("sty"), "val", style))
        elif style != "p" and current.get(qn("m:val")) == "p":
            _m_set(current, "val", "b")


def latex_to_omml(latex: str):
    """Compile a LaTeX expression into an m:oMath element for a w:p paragraph."""
    if len(latex) > 16384:
        raise MathError("Equation exceeds 16384 characters. Please split the equation.")
    nodes = _LatexMath(latex).parse()
    om = _m("oMath")
    for node in nodes:
        om.append(node)
    return om


def style_math(om, *, bold: bool, text_font: str, math_font: str):
    for fonts in om.iter(qn("w:rFonts")):
        fonts.set(qn("w:ascii"), math_font)
        fonts.set(qn("w:hAnsi"), math_font)
        fonts.set(qn("w:eastAsia"), text_font)
    if bold:
        _style_runs(om, "bi")
