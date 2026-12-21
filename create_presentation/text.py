"""Text: runs, inline markup, paragraphs and text boxes.

Text content can be given in any of these forms (``paragraphs()`` normalises them):

* a string with light markup, one paragraph per line::

      "Plain, **bold**, *italic*, ==accent==, !!warm!! and $x_i^2$ words\\n- a bullet\\n  - a sub-bullet\\n## A subhead"

* runs: ``[R("plain "), R("bold", bold=True, color="accent")]`` (one paragraph);
* a list of paragraphs, each a markup string or a list of runs;
* inline equations ``M(omml, fallback)`` (see mathml.py) can stand among the runs.

Run options: bold, italic, underline, color (palette name or hex), size (pt), font
('regular', 'title', 'bold' or a family name).
"""
import re

from pptx.dml.color import RGBColor
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.oxml import parse_xml
from pptx.oxml.ns import qn
from pptx.util import Inches, Pt

ALIGN = {"left": PP_ALIGN.LEFT, "center": PP_ALIGN.CENTER, "right": PP_ALIGN.RIGHT,
         "justify": PP_ALIGN.JUSTIFY}
ANCHOR = {"top": MSO_ANCHOR.TOP, "middle": MSO_ANCHOR.MIDDLE, "bottom": MSO_ANCHOR.BOTTOM}

MATH = "\x00math"          # marker in the text slot of an inline-equation run


def align_of(a):
    return ALIGN[a] if isinstance(a, str) else a


def anchor_of(a):
    return None if a is None else ANCHOR[a] if isinstance(a, str) else a


def R(text, **opts):
    """One run of text with its own formatting: R("word", bold=True, color="warm")."""
    return (text, opts)


def is_run(x):
    return isinstance(x, tuple) and len(x) == 2 and isinstance(x[0], str) and isinstance(x[1], dict)


# --- markup ---------------------------------------------------------------------------
_MARK = re.compile(r"(\*\*.+?\*\*|==.+?==|!!.+?!!|(?<![\w*])\*(?=\S)[^*\n]+?(?<=\S)\*(?![\w*])"
                   r"|(?<!\\)\$(?=\S)[^$\n]+?(?<=\S)(?<!\\)\$)")


def markup(s, **base):
    """Runs from a string with **bold**, *italic*, ==accent==, !!warm!! and $LaTeX$ spans
    (write \\$ for a literal dollar sign)."""
    runs = []
    for part in _MARK.split(s):
        if not part:
            continue
        o = dict(base)
        if len(part) > 2 and part[0] == part[-1] == "$" and _MARK.fullmatch(part):
            from .latex import parse as parse_latex
            from .mathml import M
            runs.append(M(parse_latex(part[1:-1])))
            continue
        part = part.replace("\\$", "$")
        if len(part) > 4 and part[:2] == part[-2:] == "**":
            o["bold"] = True; t = part[2:-2]
        elif len(part) > 4 and part[:2] == part[-2:] == "==":
            o.update(bold=True, color="accent"); t = part[2:-2]
        elif len(part) > 4 and part[:2] == part[-2:] == "!!":
            o.update(bold=True, color="warm"); t = part[2:-2]
        elif len(part) > 2 and part[0] == part[-1] == "*" and _MARK.fullmatch(part):
            o["italic"] = True; t = part[1:-1]
        else:
            t = part
        runs.append((t, o))
    return runs


def plain(content):
    """The bare text of any text content (markup removed, paragraphs joined by spaces)."""
    return " ".join("".join(t for t, o in runs if t != MATH) or ""
                    for _, _, runs in paragraphs(content)).strip()


_BULLET = re.compile(r"^( *)[-•] (.*)$")


def _line(s):
    if s.startswith("## "):
        return ("head", 0, markup(s[3:]))
    m = _BULLET.match(s)
    if m:
        return ("bullet", len(m.group(1)) // 2, markup(m.group(2)))
    return ("p", 0, markup(s))


def _dict_run(d):
    """A run written as a mapping in deck files: {text: "...", bold: true, color: muted}."""
    d = dict(d)
    return (str(d.pop("text", "")), d)


def paragraphs(content):
    """Normalise text content to [(kind, level, runs)], kind = 'p' | 'bullet' | 'head'.
    Deck files may also give runs as mappings: [{text: "a", bold: true}, {text: "b"}]."""
    if content is None:
        return []
    if isinstance(content, dict):
        return [("p", 0, [_dict_run(content)])]
    if isinstance(content, list) and content and all(isinstance(x, dict) for x in content):
        return [("p", 0, [_dict_run(x) for x in content])]
    if isinstance(content, str):
        return [_line(ln) for ln in content.split("\n")]
    if is_run(content):
        return [("p", 0, [content])]
    content = list(content)
    if content and all(is_run(x) for x in content):
        return [("p", 0, content)]
    out = []
    for item in content:
        if isinstance(item, str):
            out += [_line(ln) for ln in item.split("\n")]
        elif is_run(item):
            out.append(("p", 0, [item]))
        elif isinstance(item, dict):
            out.append(("p", 0, [_dict_run(item)]))
        else:
            out.append(("p", 0, [_dict_run(x) if isinstance(x, dict) else x for x in item]))
    return out


# --- writing runs ---------------------------------------------------------------------
def set_font(run, th, size, color="body", bold=False, italic=False, font=None, underline=False):
    face, bold = th.face(font, bold)
    f = run.font
    f.size = Pt(size); f.bold = bold; f.italic = italic
    if underline:
        f.underline = True
    f.color.rgb = RGBColor.from_string(th.color(color))
    f.name = face
    rPr = run._r.get_or_add_rPr()
    rPr.set("lang", th.labels.get("tag", "en-US"))
    for tag in ("a:latin", "a:ea", "a:cs"):
        el = rPr.find(qn(tag))
        if el is None:
            el = rPr.makeelement(qn(tag), {}); rPr.append(el)
        el.set("typeface", face)


def write_runs(p, th, runs, size, color="body", bold=False, italic=False, font=None):
    """Append runs (and inline equations) to a paragraph."""
    from .mathml import emit_inline
    math_sz, math_color = None, None
    for t, o in runs:
        if t == MATH:
            sz = o.get("size", size)
            math_sz = max(math_sz or 0, sz)
            math_color = o.get("color", math_color or color)
            emit_inline(p, o["omml"], o.get("fallback", ""), sz)
            continue
        r = p.add_run(); r.text = t
        set_font(r, th, o.get("size", size), o.get("color", color), bold=o.get("bold", bold),
                 italic=o.get("italic", italic), font=o.get("font", font),
                 underline=o.get("underline", False))
    if math_sz is not None:
        # an inline equation takes its size and colour from the paragraph defaults
        pPr = p._p.get_or_add_pPr()
        dr = pPr.find(qn("a:defRPr"))
        if dr is None:
            dr = pPr.makeelement(qn("a:defRPr"), {}); pPr.append(dr)
        dr.set("sz", str(int(math_sz * 100)))
        sf = dr.makeelement(qn("a:solidFill"), {})
        sf.append(sf.makeelement(qn("a:srgbClr"), {"val": th.color(math_color)}))
        dr.insert(0, sf)
    return p


def set_bullet(p, th, level=0, color="accent", indent=0.28):
    pPr = p._p.get_or_add_pPr()
    pPr.set("marL", str(int(Inches(indent) * (level + 1))))
    pPr.set("indent", str(int(-Inches(indent))))
    clr = pPr.makeelement(qn("a:buClr"), {})
    clr.append(clr.makeelement(qn("a:srgbClr"), {"val": th.color(color)}))
    pPr.append(clr)
    pPr.append(pPr.makeelement(qn("a:buFont"), {"typeface": "Arial"}))
    pPr.append(pPr.makeelement(qn("a:buChar"), {"char": "•" if level == 0 else "–"}))


def hanging(p, indent=0.4):
    pPr = p._p.get_or_add_pPr()
    pPr.set("marL", str(int(Inches(indent)))); pPr.set("indent", str(int(-Inches(indent))))


def write_paragraphs(tf, th, content, size, color="body", align="left", space=6, ls=None,
                     font=None, bold=False, italic=False, head_color="accent",
                     bullet_color="accent", force_bullets=False, before=0):
    """Fill a text frame (its existing paragraphs are replaced)."""
    paras = paragraphs(content)
    if force_bullets:
        paras = [("bullet", lvl, runs) if kind == "p" else (kind, lvl, runs)
                 for kind, lvl, runs in paras]
    for extra in list(tf.paragraphs[1:]):
        extra._p.getparent().remove(extra._p)
    first = tf.paragraphs[0]
    for r in list(first.runs):
        r._r.getparent().remove(r._r)
    for i, (kind, level, runs) in enumerate(paras):
        p = first if i == 0 else tf.add_paragraph()
        p.alignment = align_of(align)
        p.space_after = Pt(space if i < len(paras) - 1 else 0)
        p.space_before = Pt(before)
        if ls is not None:
            p.line_spacing = ls
        if kind == "head":
            write_runs(p, th, runs, size, color=head_color, bold=True, font=font)
            p.space_after = Pt(min(space, 4))
        else:
            if kind == "bullet":
                set_bullet(p, th, level, bullet_color)
            write_runs(p, th, runs, size, color=color, bold=bold, italic=italic, font=font)
    return tf


def textbox(slide, box, anchor=None, margins=0.0, wrap=True):
    x, y, w, h = box
    tb = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = tb.text_frame
    tf.word_wrap = wrap
    m = Inches(margins)
    tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = m
    if anchor is not None:
        tf.vertical_anchor = anchor_of(anchor)
    return tb, tf


def replace_text_keep_style(shape, lines):
    """Replace a designed text box's text line by line. The first paragraph and its
    first run are the model for every line, so the designer's font, size and colour stay."""
    import copy
    if isinstance(lines, str):
        lines = lines.split("\n")
    tf = shape.text_frame
    model = copy.deepcopy(tf.paragraphs[0]._p)
    runs = model.findall(qn("a:r"))
    if not runs:
        r = parse_xml('<a:r xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">'
                      '<a:t/></a:r>')
        end = model.find(qn("a:endParaRPr"))
        (end.addprevious(r) if end is not None else model.append(r))
        runs = [r]
    for r in runs[1:] + model.findall(qn("a:br")) + model.findall(qn("a:fld")):
        model.remove(r)
    for p in list(tf.paragraphs):
        p._p.getparent().remove(p._p)
    for ln in lines:
        p = copy.deepcopy(model)
        p.find(qn("a:r")).find(qn("a:t")).text = ln
        tf._txBody.append(p)
