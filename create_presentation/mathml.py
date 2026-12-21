"""Equations: native, editable Office math (OMML) that also renders in LibreOffice.

Build an equation from small pieces. Each piece carries three forms at once: OMML (the
editable equation PowerPoint shows), LaTeX (rendered to a picture with matplotlib, the
fallback LibreOffice and other viewers show) and plain text (the last-resort fallback)::

    from create_presentation.mathml import mr, frac, sub, nary, abs_, hat
    mae = mr("MAE", plain=True) + mr(" = ") + frac("1", "n") * nary("∑", "i=1", "n",
          abs_(sub("y", "i") + mr("−") + sub(hat("y"), "i")))
    s.equation(box, mae)                          # block equation
    s.text(box, [R("where "), M(sub("y", "i")), R(" is ...")])   # inline (text fallback)

Pieces combine with ``+`` (``*`` is the same, for readability). Strings passed to the
builders become math runs. Without matplotlib (``pip install matplotlib``) the fallback is
plain text; PowerPoint still shows the real equation.
"""
from pptx.oxml import parse_xml
from pptx.oxml.ns import qn

from .text import MATH

NS = ('xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
      'xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" '
      'xmlns:a14="http://schemas.microsoft.com/office/drawing/2010/main" '
      'xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"')


def esc(t):
    return t.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")


_TEX_ESC = {"\\": r"\backslash ", "%": r"\%", "#": r"\#", "$": r"\$", "&": r"\&", "_": r"\_",
            "{": r"\{", "}": r"\}", "^": r"\^{}", "~": r"\sim ", " ": r"\ ", "−": "-"}
_TEX_OPS = {"∑": r"\sum", "∏": r"\prod", "∫": r"\int", "∮": r"\oint", "⋃": r"\bigcup", "⋂": r"\bigcap"}


class Math:
    """An equation fragment: .omml, .latex and .text. Combine with + (or *)."""

    def __init__(self, omml, latex, text):
        self.omml, self.latex, self.text = omml, latex, text

    def __add__(self, other):
        o = m(other)
        return Math(self.omml + o.omml, self.latex + o.latex, self.text + o.text)

    __mul__ = __add__

    def __radd__(self, other):
        return m(other) + self

    def __repr__(self):
        return f"Math({self.text!r})"


def m(x):
    """Coerce a string to a math run; Math passes through."""
    return x if isinstance(x, Math) else mr(str(x))


_UNI_TEX = None


def _tex_char(ch):
    """LaTeX for one character: escapes, and Greek/symbols back to commands (mathtext
    fonts do not have every Unicode symbol)."""
    global _UNI_TEX
    if _UNI_TEX is None:
        from .latex import SYMBOLS
        _UNI_TEX = {}
        for k, v in SYMBOLS.items():
            if k.isalpha() and len(v) == 1:
                _UNI_TEX.setdefault(v, "\\" + k + " ")
        _UNI_TEX.update({"∑": r"\sum ", "∏": r"\prod ", "∫": r"\int ", "\u2009": r"\,", "\u2005": r"\;",
                         "\u2003": r"\quad "})
    return _TEX_ESC.get(ch) or _UNI_TEX.get(ch) or ch


def mr(text, plain=False):
    """A math run. Letters are italic (math style) unless plain=True."""
    sty = '<m:rPr><m:sty m:val="p"/></m:rPr>' if plain else ""
    tex = "".join(_tex_char(ch) for ch in text)
    if plain and text.strip() and any(c.isalpha() for c in text):
        tex = r"\mathrm{" + tex + "}"
    return Math(f"<m:r>{sty}<m:t>{esc(text)}</m:t></m:r>", tex, text)


def sup(base, s):
    b, s = m(base), m(s)
    return Math(f"<m:sSup><m:e>{b.omml}</m:e><m:sup>{s.omml}</m:sup></m:sSup>",
                f"{{{b.latex}}}^{{{s.latex}}}", f"{b.text}^{_paren(s.text)}")


def sub(base, s):
    b, s = m(base), m(s)
    return Math(f"<m:sSub><m:e>{b.omml}</m:e><m:sub>{s.omml}</m:sub></m:sSub>",
                f"{{{b.latex}}}_{{{s.latex}}}", f"{b.text}_{_paren(s.text)}")


def subsup(base, s, p):
    b, s, p = m(base), m(s), m(p)
    return Math(f"<m:sSubSup><m:e>{b.omml}</m:e><m:sub>{s.omml}</m:sub><m:sup>{p.omml}</m:sup></m:sSubSup>",
                f"{{{b.latex}}}_{{{s.latex}}}^{{{p.latex}}}", f"{b.text}_{_paren(s.text)}^{_paren(p.text)}")


def frac(num, den):
    n, d = m(num), m(den)
    return Math(f"<m:f><m:num>{n.omml}</m:num><m:den>{d.omml}</m:den></m:f>",
                rf"\frac{{{n.latex}}}{{{d.latex}}}", f"{_paren(n.text)}/{_paren(d.text)}")


def delim(inner, beg="(", end=")"):
    i = m(inner)
    tb = {"{": r"\{", "}": r"\}", "|": "|", "‖": r"\|", "⟨": r"\langle", "⟩": r"\rangle"}
    return Math(f'<m:d><m:dPr><m:begChr m:val="{esc(beg)}"/><m:endChr m:val="{esc(end)}"/></m:dPr>'
                f"<m:e>{i.omml}</m:e></m:d>",
                rf"\left{tb.get(beg, beg)}{i.latex}\right{tb.get(end, end)}", f"{beg}{i.text}{end}")


def abs_(inner):
    return delim(inner, "|", "|")


def sqrt(inner, degree=None):
    i = m(inner)
    if degree is None:
        return Math(f'<m:rad><m:radPr><m:degHide m:val="1"/></m:radPr><m:deg/><m:e>{i.omml}</m:e></m:rad>',
                    rf"\sqrt{{{i.latex}}}", f"√({i.text})")
    d = m(degree)
    return Math(f"<m:rad><m:deg>{d.omml}</m:deg><m:e>{i.omml}</m:e></m:rad>",
                rf"\sqrt[{d.latex}]{{{i.latex}}}", f"{d.text}√({i.text})")


def nary(op, lower="", upper="", body=""):
    """∑, ∏, ∫ ... with limits below/above ('' omits a limit)."""
    lo, up, b = m(lower), m(upper), m(body)
    hide = ('<m:subHide m:val="1"/>' if not lo.text else "") + ('<m:supHide m:val="1"/>' if not up.text else "")
    tex = _TEX_OPS.get(op, op) + (f"_{{{lo.latex}}}" if lo.text else "") + (f"^{{{up.latex}}}" if up.text else "")
    txt = op + (f"_{_paren(lo.text)}" if lo.text else "") + (f"^{_paren(up.text)}" if up.text else "")
    return Math(f'<m:nary><m:naryPr><m:chr m:val="{esc(op)}"/><m:limLoc m:val="undOvr"/>{hide}</m:naryPr>'
                f"<m:sub>{lo.omml}</m:sub><m:sup>{up.omml}</m:sup><m:e>{b.omml}</m:e></m:nary>",
                f"{tex}{{{b.latex}}}", f"{txt} {b.text}")


def _acc(char, tex, txt_mark):
    def f(inner):
        i = m(inner)
        return Math(f'<m:acc><m:accPr><m:chr m:val="{char}"/></m:accPr><m:e>{i.omml}</m:e></m:acc>',
                    rf"\{tex}{{{i.latex}}}", i.text + txt_mark)
    return f


hat = _acc("̂", "hat", "̂")
bar = _acc("̅", "bar", "̅")
tilde = _acc("̃", "tilde", "̃")
dot = _acc("̇", "dot", "̇")
vec = _acc("⃗", "vec", "⃗")


def raw(omml, latex="", text=""):
    """A fragment from hand-written OMML (with optional LaTeX/text for the fallbacks)."""
    return Math(omml, latex, text)


def _paren(t):
    return t if len(t) <= 1 or t.isalnum() else f"({t})"


# --- placing equations ----------------------------------------------------------------
def M(expr, fallback=None, size=None, color=None):
    """An inline equation among runs: [R("where "), M(sub("y", "i"))]. Viewers without
    OMML support (LibreOffice) show the plain-text fallback."""
    if isinstance(expr, str) and expr.lstrip().startswith("<m:"):
        e = raw(expr, "", fallback or "")          # hand-written OMML
    else:
        e = m(expr)
    o = {"omml": e.omml, "fallback": fallback if fallback is not None else e.text}
    if size is not None:
        o["size"] = size
    if color is not None:
        o["color"] = color
    return (MATH, o)


def emit_inline(p, omml, fallback, size):
    sz = int(size * 100)
    el = parse_xml(f'<mc:AlternateContent {NS}>'
                   f'<mc:Choice Requires="a14"><a14:m><m:oMath>{omml}</m:oMath></a14:m></mc:Choice>'
                   f'<mc:Fallback><a:r><a:rPr sz="{sz}"/><a:t>{esc(fallback)}</a:t></a:r>'
                   f'</mc:Fallback></mc:AlternateContent>')
    end = p._p.find(qn("a:endParaRPr"))
    (end.addprevious(el) if end is not None else p._p.append(el))


def block_paragraph(omml, fallback, size=18, align="l", space=12, color="000000"):
    sz = int(size * 100)
    jc = {"l": "left", "ctr": "center", "r": "right"}[align]
    return parse_xml(
        f'<a:p {NS}><a:pPr algn="{align}"><a:spcAft><a:spcPts val="{space * 100}"/></a:spcAft>'
        f'<a:defRPr sz="{sz}"><a:solidFill><a:srgbClr val="{color}"/></a:solidFill></a:defRPr></a:pPr>'
        f'<mc:AlternateContent><mc:Choice Requires="a14"><a14:m>'
        f'<m:oMathPara><m:oMathParaPr><m:jc m:val="{jc}"/></m:oMathParaPr>'
        f'<m:oMath>{omml}</m:oMath></m:oMathPara></a14:m></mc:Choice>'
        f'<mc:Fallback><a:r><a:rPr sz="{sz}"/><a:t>{esc(fallback)}</a:t></a:r></mc:Fallback>'
        f'</mc:AlternateContent></a:p>')


def latex_png(latex, path, size_pt, color_hex, dpi=300):
    """Render LaTeX (matplotlib mathtext subset) to a transparent PNG. Returns the size in
    inches, or None when matplotlib is not installed or cannot parse the formula."""
    try:
        import matplotlib
        matplotlib.use("Agg")
        from matplotlib import pyplot as plt
    except ImportError:
        return None
    with matplotlib.rc_context({"mathtext.fontset": "cm"}):
        fig = plt.figure(figsize=(0.01, 0.01))
        fig.text(0, 0, f"${latex}$", fontsize=size_pt, color="#" + color_hex)
        try:
            fig.savefig(path, dpi=dpi, transparent=True, bbox_inches="tight", pad_inches=0.02)
        except Exception as e:      # mathtext parse error
            print(f"warning: cannot render equation picture ({e.__class__.__name__}): {latex}")
            return None
        finally:
            plt.close(fig)
    from PIL import Image
    w, h = Image.open(path).size
    return w / dpi, h / dpi


def wrap_alternate(choice_el, fallback_el):
    """Put a native-equation shape and its picture fallback into mc:AlternateContent:
    PowerPoint shows the equation, other viewers the picture."""
    ac = parse_xml(f'<mc:AlternateContent {NS}><mc:Choice Requires="a14"/><mc:Fallback/></mc:AlternateContent>')
    choice_el.addprevious(ac)
    ac[0].append(choice_el)
    ac[1].append(fallback_el)
    return ac
