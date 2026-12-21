"""A LaTeX subset -> Math (mathml.py), so deck files can write equations as LaTeX and
still get native, editable Office equations.

Supported: groups {…}; _ and ^ (any order); \\frac \\dfrac \\tfrac; \\sqrt[n]{…};
\\sum \\prod \\int \\oint \\bigcup \\bigcap with limits (the next item is the body);
\\hat \\widehat \\bar \\overline \\tilde \\dot \\vec; \\left( … \\right) with ( [ { | ‖ ⟨;
|…| as absolute value; \\mathrm \\text \\operatorname \\mathbf (upright text); function
names (\\log \\exp \\sin …); Greek letters; common relations, operators and arrows;
spacing commands (\\, \\; \\quad) and escapes (\\% \\{ \\} \\_ \\#).

    parse(r"\\mathrm{MAE} = \\frac{1}{n}\\sum_{i=1}^{n} |y_i - \\hat{y}_i|")
"""
import re

from .mathml import Math, abs_, delim, frac, mr, nary, sqrt, sub, subsup, sup, hat, bar, tilde, dot, vec

SYMBOLS = {
    # Greek
    "alpha": "α", "beta": "β", "gamma": "γ", "delta": "δ", "epsilon": "ϵ", "varepsilon": "ε",
    "zeta": "ζ", "eta": "η", "theta": "θ", "vartheta": "ϑ", "iota": "ι", "kappa": "κ",
    "lambda": "λ", "mu": "μ", "nu": "ν", "xi": "ξ", "pi": "π", "varpi": "ϖ", "rho": "ρ",
    "sigma": "σ", "varsigma": "ς", "tau": "τ", "upsilon": "υ", "phi": "ϕ", "varphi": "φ",
    "chi": "χ", "psi": "ψ", "omega": "ω", "Gamma": "Γ", "Delta": "Δ", "Theta": "Θ",
    "Lambda": "Λ", "Xi": "Ξ", "Pi": "Π", "Sigma": "Σ", "Upsilon": "Υ", "Phi": "Φ", "Psi": "Ψ",
    "Omega": "Ω",
    # operators and relations
    "cdot": "·", "times": "×", "div": "÷", "pm": "±", "mp": "∓", "ast": "∗", "circ": "∘",
    "le": "≤", "leq": "≤", "ge": "≥", "geq": "≥", "ne": "≠", "neq": "≠", "approx": "≈",
    "sim": "∼", "simeq": "≃", "equiv": "≡", "propto": "∝", "ll": "≪", "gg": "≫",
    "in": "∈", "notin": "∉", "subset": "⊂", "subseteq": "⊆", "supset": "⊃", "cup": "∪",
    "cap": "∩", "emptyset": "∅", "forall": "∀", "exists": "∃", "neg": "¬", "land": "∧",
    "lor": "∨", "infty": "∞", "partial": "∂", "nabla": "∇", "prime": "′", "degree": "°",
    "to": "→", "rightarrow": "→", "leftarrow": "←", "Rightarrow": "⇒", "Leftarrow": "⇐",
    "leftrightarrow": "↔", "Leftrightarrow": "⇔", "mapsto": "↦", "uparrow": "↑", "downarrow": "↓",
    "ldots": "…", "dots": "…", "cdots": "⋯", "vdots": "⋮", "langle": "⟨", "rangle": "⟩",
    "lfloor": "⌊", "rfloor": "⌋", "lceil": "⌈", "rceil": "⌉", "hbar": "ℏ", "ell": "ℓ",
    "|": "‖", "%": "%", "{": "{", "}": "}", "_": "_", "#": "#", "&": "&", "$": "$",
}
SPACES = {",": " ", ";": " ", ":": " ", "!": "", "quad": " ", "qquad": "  ",
          " ": " "}
FUNCS = {"log", "ln", "exp", "sin", "cos", "tan", "cot", "sec", "csc", "arcsin", "arccos", "arctan",
         "sinh", "cosh", "tanh", "max", "min", "arg", "argmax", "argmin", "det", "dim", "lim", "sup",
         "inf", "Pr", "deg", "gcd", "mod", "sgn", "softmax", "Var", "Cov", "E"}
NARY = {"sum": "∑", "prod": "∏", "int": "∫", "iint": "∬", "oint": "∮", "bigcup": "⋃", "bigcap": "⋂"}
ACCENTS = {"hat": hat, "widehat": hat, "bar": bar, "overline": bar, "tilde": tilde, "widetilde": tilde,
           "dot": dot, "vec": vec}
TEXT_CMDS = {"mathrm", "text", "textrm", "operatorname", "mathbf", "textbf", "mathit", "mathsf"}
FRACS = {"frac", "dfrac", "tfrac", "cfrac"}
DELIMS = {"(": "(", ")": ")", "[": "[", "]": "]", "\\{": "{", "\\}": "}", "|": "|", "\\|": "‖",
          "\\langle": "⟨", "\\rangle": "⟩", ".": "", "\\lfloor": "⌊", "\\rfloor": "⌋",
          "\\lceil": "⌈", "\\rceil": "⌉"}

_TOKEN = re.compile(r"\\[A-Za-z]+|\\.|\d+(?:\.\d+)?|\s+|.", re.S)


class LatexError(ValueError):
    pass


class _P:
    def __init__(self, src):
        self.src = src
        self.toks = [t for t in _TOKEN.findall(src) if not t.isspace()]
        self.i = 0

    def peek(self):
        return self.toks[self.i] if self.i < len(self.toks) else None

    def next(self):
        t = self.peek()
        if t is None:
            raise LatexError(f"unexpected end of formula: {self.src!r}")
        self.i += 1
        return t

    def expect(self, t):
        got = self.next()
        if got != t:
            raise LatexError(f"expected {t!r}, got {got!r} in {self.src!r}")

    # sequence of items until a stop token
    def seq(self, stops=()):
        out = Math("", "", "")
        while self.peek() is not None and self.peek() not in stops:
            out = out + self.item()
        return out

    def group(self):
        """{…} or a single item (for arguments of \\frac, _, ^, …)."""
        if self.peek() == "{":
            self.next()
            g = self.seq(("}",))
            self.expect("}")
            return g
        return self.atom()

    def raw_group(self):
        self.expect("{")
        depth, buf = 1, []
        while True:
            t = self.next()
            if t == "{":
                depth += 1
            elif t == "}":
                depth -= 1
                if depth == 0:
                    break
            buf.append(t)
        return "".join(b[1:] if b.startswith("\\") and len(b) == 2 else b for b in buf)

    def item(self):
        """An atom with optional sub/superscripts."""
        if self.peek() in ("\\sum", "\\prod", "\\int", "\\iint", "\\oint", "\\bigcup", "\\bigcap"):
            return self.nary()
        base = self.atom()
        return self.scripts(base)

    def scripts(self, base):
        lo = hi = None
        while self.peek() in ("_", "^"):
            if self.next() == "_":
                lo = self.group()
            else:
                hi = self.group()
        if lo is not None and hi is not None:
            return subsup(base, lo, hi)
        if lo is not None:
            return sub(base, lo)
        if hi is not None:
            return sup(base, hi)
        return base

    def nary(self):
        op = NARY[self.next()[1:]]
        lo = hi = ""
        while self.peek() in ("_", "^", "\\limits", "\\nolimits"):
            t = self.next()
            if t == "_":
                lo = self.group()
            elif t == "^":
                hi = self.group()
        body = self.item() if self.peek() not in (None, "}", "\\right") else Math("", "", "")
        return nary(op, lo, hi, body)

    def atom(self):
        t = self.next()
        if t == "{":
            g = self.seq(("}",))
            self.expect("}")
            return g
        if t == "|":
            inner = self.seq(("|",))
            self.expect("|")
            return abs_(inner)
        if t == "\\left":
            beg = self.next()
            inner = self.seq(("\\right",))
            self.expect("\\right")
            end = self.next()
            return delim(inner, DELIMS.get(beg, beg), DELIMS.get(end, end))
        if t.startswith("\\") and len(t) > 1:
            name = t[1:]
            if name in FRACS:
                return frac(self.group(), self.group())
            if name == "sqrt":
                deg = None
                if self.peek() == "[":
                    self.next()
                    deg = self.seq(("]",))
                    self.expect("]")
                return sqrt(self.group(), deg)
            if name in ACCENTS:
                return ACCENTS[name](self.group())
            if name in TEXT_CMDS:
                return mr(self.raw_group(), plain=True)
            if name in FUNCS:
                return mr(name, plain=True)
            if name in SPACES:
                return mr(SPACES[name], plain=True) if SPACES[name] else Math("", "", "")
            if name in SYMBOLS:
                return mr(SYMBOLS[name])
            if name in ("left", "right"):
                raise LatexError(f"unbalanced \\{name} in {self.src!r}")
            raise LatexError(f"unsupported command {t!r} in {self.src!r} (see create_presentation/latex.py)")
        if t == "-":
            return mr("−")
        if t == "*":
            return mr("∗")
        if t == "'":
            return mr("′")
        if t[0].isdigit():
            return mr(t)
        return mr(t)


def parse(src):
    """Math from a LaTeX string (without the surrounding $)."""
    p = _P(src.strip().strip("$"))
    out = p.seq()
    if p.peek() is not None:
        raise LatexError(f"unexpected {p.peek()!r} in {src!r}")
    return out
