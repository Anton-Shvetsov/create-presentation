"""Making themes: copy/extend an existing theme, or derive one from a .pptx template.

``from_template`` reads a designer's template and guesses a theme from it:

* slide size;
* colours: from what the sample slides actually use (text and fills, weighted by amount),
  falling back to the template's colour scheme. Brand templates often keep the Office
  default scheme and paint brand colours directly on the slides, so usage wins;
* fonts: the most used typefaces of large (titles) and small (body) text, falling back to
  the theme fonts;
* grid and title size: from the title and body placeholders of the content layout;
* logo: pictures on the master/layout are drawn by the template itself; otherwise a small
  picture repeated on several sample slides is exported as the logo.

The result is a starting point: open the TOML, check the colours, then run
``create-presentation theme preview <theme>`` and look at the PNGs.
"""
import colorsys
import hashlib
import os
from collections import Counter

from lxml import etree
from pptx import Presentation
from pptx.opc.constants import RELATIONSHIP_TYPE as RT

from .theme import DEFAULTS, Theme, find_theme, load_raw

NS = {"a": "http://schemas.openxmlformats.org/drawingml/2006/main",
      "p": "http://schemas.openxmlformats.org/presentationml/2006/main"}
EMU = 914400
CONTENT_LAYOUTS = ("title only", "только заголовок", "title and content", "заголовок и объект")


# --- TOML writing ---------------------------------------------------------------------
def _v(v):
    if isinstance(v, bool):
        return "true" if v else "false"
    if isinstance(v, (int, float)):
        return repr(round(v, 3)) if isinstance(v, float) else str(v)
    if isinstance(v, list):
        return "[" + ", ".join(_v(x) for x in v) + "]"
    return '"' + str(v).replace("\\", "\\\\").replace('"', '\\"') + '"'


def dump_toml(data, header=""):
    """A small TOML writer for theme dicts (scalars, lists, nested tables)."""
    out = [header.rstrip(), ""] if header else []

    def table(d, prefix):
        scal = {k: v for k, v in d.items() if not isinstance(v, dict)}
        subs = {k: v for k, v in d.items() if isinstance(v, dict)}
        if prefix and (scal or not subs):
            out.append(f"[{prefix}]")
        for k, v in scal.items():
            out.append(f"{k} = {_v(v)}")
        if scal:
            out.append("")
        for k, v in subs.items():
            table(v, f"{prefix}.{k}" if prefix else k)

    table({k: v for k, v in data.items() if not k.startswith("_")}, "")
    return "\n".join(out).rstrip() + "\n"


def _relpaths(data, out_path):
    """Make the theme's file paths relative to the folder of the file being written."""
    base = os.path.dirname(os.path.abspath(out_path))
    for sect, key in (("chrome", "logo"), ("template", "file")):
        v = data.get(sect, {}).get(key)
        if v and os.path.isabs(v):
            data[sect][key] = os.path.relpath(v, base).replace(os.sep, "/")
    return data


def default_out(name, out=None):
    if out:
        return os.path.abspath(out if out.endswith(".toml") else os.path.join(out, name + ".toml"))
    from .settings import Settings
    dirs = Settings().theme_dirs()
    return os.path.join(dirs[0] if dirs else os.getcwd(), name + ".toml")


# --- new theme from an existing one ------------------------------------------------------
def new_theme(name, base="blue", out=None, extends=False, description="", force=False):
    """Write NAME.toml: a full editable copy of `base`, or (extends=True) a short file that
    inherits from it and lists the most common keys to override as comments."""
    path = default_out(name, out)
    if os.path.exists(path) and not force:
        raise FileExistsError(f"{path} exists (use --force)")
    os.makedirs(os.path.dirname(path), exist_ok=True)
    if extends:
        base_ref = base if os.sep not in base and "/" not in base else os.path.relpath(
            find_theme(base), os.path.dirname(path))
        text = (f'# Theme "{name}": inherits everything from "{base}"; uncomment what you change.\n'
                f'# All keys: docs/themes.md\nname = "{name}"\ndescription = {_v(description)}\n'
                f'extends = {_v(base_ref)}\n\n'
                '# [colors]\n# accent = "006CDC"\n# title = "006CDC"\n# warm = "D9480F"\n# box = "E8F1FC"\n\n'
                '# [fonts]\n# regular = "Arial"\n# bold = ""\n\n'
                '# [chrome]\n# logo = "logo.png"          # relative to this file\n# page = "blocks"            # blocks | number | none\n')
    else:
        raw = load_raw(base)
        raw = {k: v for k, v in raw.items() if not k.startswith("_")}
        full = _relpaths(_merge_defaults(raw), path)
        full["name"], full["description"] = name, description or f"Copy of {base}"
        text = dump_toml(full, f'# Theme "{name}" (copied from "{base}"). All keys: docs/themes.md')
    with open(path, "w", encoding="utf-8") as f:
        f.write(text)
    return path


def _merge_defaults(raw):
    from .theme import _merge
    return _merge(DEFAULTS, raw)


# --- colour helpers ---------------------------------------------------------------------
def _rgb(h):
    return tuple(int(h[i:i + 2], 16) / 255 for i in (0, 2, 4))


def _hex(rgb):
    return "".join(f"{round(max(0, min(1, c)) * 255):02X}" for c in rgb)


def mix(a, b, t):
    """Blend colour a towards b by t (0 = a, 1 = b)."""
    ra, rb = _rgb(a), _rgb(b)
    return _hex(tuple(x + (y - x) * t for x, y in zip(ra, rb)))


def _hls(h):
    return colorsys.rgb_to_hls(*_rgb(h))


def _saturated(h):
    l, s = _hls(h)[1], _hls(h)[2]
    return s > 0.35 and 0.12 < l < 0.85


def _luma(h):
    r, g, b = _rgb(h)
    return 0.2126 * r + 0.7152 * g + 0.0722 * b


def _lin(c):
    return c / 12.92 if c <= 0.03928 else ((c + 0.055) / 1.055) ** 2.4


def contrast(a, b):
    """WCAG contrast ratio of two colours (1..21); 3 is the minimum for large text."""
    la, lb = (0.2126 * _lin(r) + 0.7152 * _lin(g) + 0.0722 * _lin(bb) for r, g, bb in (_rgb(a), _rgb(b)))
    hi, lo = max(la, lb), min(la, lb)
    return (hi + 0.05) / (lo + 0.05)


def readable(c, bg, ink, ratio=3.0):
    """`c`, darkened (or lightened) towards `ink` until it reaches `ratio` against `bg`."""
    t = 0.0
    out = c
    while contrast(out, bg) < ratio and t < 1:
        t += 0.05
        out = mix(c, ink, t)
    return out


def _hue_dist(a, b):
    d = abs(_hls(a)[0] - _hls(b)[0])
    return min(d, 1 - d) * 360


# --- reading a template -----------------------------------------------------------------
def _scheme(prs):
    theme = etree.fromstring(prs.slide_master.part.part_related_by(RT.THEME).blob)
    colors = {}
    cs = theme.find(".//a:clrScheme", NS)
    for el in cs if cs is not None else []:
        c = el[0]
        colors[etree.QName(el).localname] = (c.get("lastClr") or c.get("val") or "000000").upper()
    fonts = {}
    for role in ("major", "minor"):
        lat = theme.find(f".//a:{role}Font/a:latin", NS)
        fonts[role] = lat.get("typeface") if lat is not None else ""
    return colors, fonts


def _color_of(el, scheme):
    """srgbClr / schemeClr / sysClr inside a fill element -> hex or None."""
    if el is None:
        return None
    for c in el:
        tag = etree.QName(c).localname
        if tag == "srgbClr":
            return c.get("val").upper()
        if tag == "sysClr":
            return (c.get("lastClr") or "000000").upper()
        if tag == "schemeClr":
            key = {"tx1": "dk1", "bg1": "lt1", "tx2": "dk2", "bg2": "lt2"}.get(c.get("val"), c.get("val"))
            return scheme.get(key)
    return None


def _usage(prs, scheme, scheme_fonts):
    """Weighted counters of colours and fonts used on the sample slides."""
    big_col, small_col, fill_col = Counter(), Counter(), Counter()
    big_font, small_font = Counter(), Counter()
    sizes = []
    runs = []
    for slide in prs.slides:
        root = slide._element
        for r in root.iter("{%s}r" % NS["a"]):
            t = r.find("a:t", NS)
            n = len((t.text or "").strip()) if t is not None else 0
            if not n:
                continue
            rpr = r.find("a:rPr", NS)
            sz = int(rpr.get("sz")) / 100 if rpr is not None and rpr.get("sz") else None
            col = _color_of(rpr.find("a:solidFill", NS), scheme) if rpr is not None else None
            lat = rpr.find("a:latin", NS) if rpr is not None else None
            face = lat.get("typeface") if lat is not None else None
            if face in ("+mj-lt", "+mn-lt"):
                face = scheme_fonts["major" if face == "+mj-lt" else "minor"]
            runs.append((n, sz, col, face))
            if sz:
                sizes.append(sz)
        for sp in root.iter("{%s}spPr" % NS["p"]):
            col = _color_of(sp.find("a:solidFill", NS), scheme)
            xfrm = sp.find("a:xfrm/a:ext", NS)
            if col and xfrm is not None:
                area = int(xfrm.get("cx")) * int(xfrm.get("cy")) / EMU ** 2
                fill_col[col] += min(area, 20)
    cut = sorted(sizes)[int(len(sizes) * 0.8)] if sizes else 24
    for n, sz, col, face in runs:
        big = sz is not None and sz >= max(cut, 20)
        if col:
            (big_col if big else small_col)[col] += n
        if face:
            (big_font if big else small_font)[face] += n
    return big_col, small_col, fill_col, big_font, small_font


def _pick_layout(prs, name=None):
    lays = list(prs.slide_layouts)
    if name:
        for l in lays:
            if l.name == name:
                return l
        raise KeyError(f"no layout {name!r}; layouts: {', '.join(l.name for l in lays)}")
    for want in CONTENT_LAYOUTS:
        for l in lays:
            if l.name.lower() == want:
                return l
    with_title = [l for l in lays if any(p.placeholder_format.idx == 0 for p in l.placeholders)]
    return min(with_title or lays, key=lambda l: len(l.placeholders))


def _style_size(prs, style):
    el = prs.slide_master._element.find(f".//p:txStyles/p:{style}/a:lvl1pPr/a:defRPr", NS)
    return int(el.get("sz")) / 100 if el is not None and el.get("sz") else None


def _master_pictures(prs, layout):
    pics = []
    for container in (prs.slide_master, layout):
        pics += [s for s in container.shapes if s.shape_type == 13]
    return pics


def _repeated_logo(prs, out_dir, name):
    """A small picture used on several sample slides (or the only slide) -> logo file."""
    W, H = prs.slide_width, prs.slide_height
    seen, blobs = Counter(), {}
    for slide in prs.slides:
        hashes = set()
        for sh in slide.shapes:
            if sh.shape_type != 13:
                continue
            if sh.width * sh.height > 0.03 * W * H:
                continue
            cx, cy = sh.left + sh.width / 2, sh.top + sh.height / 2
            if not (cy < 0.25 * H or cy > 0.8 * H) or 0.3 * W < cx < 0.7 * W:
                continue          # logos sit in a corner band
            h = hashlib.sha1(sh.image.blob).hexdigest()
            blobs[h] = sh.image
            hashes.add(h)
        seen.update(hashes)
    if not seen:
        return None
    h, count = seen.most_common(1)[0]
    if count < 2 and len(prs.slides) > 1:
        return None
    img = blobs[h]
    path = os.path.join(out_dir, f"{name}-logo.{img.ext}")
    with open(path, "wb") as f:
        f.write(img.blob)
    return path


def from_template(pptx, name=None, out=None, layout=None, use_template=True, copy=True, force=False):
    """Write a theme TOML derived from `pptx`. Returns (path, notes). With copy=True the
    template is copied next to the theme (NAME.pptx), so the theme folder is self-contained
    and can be moved to another machine; copy=False references the file where it is."""
    pptx = os.path.abspath(pptx)
    name = name or os.path.splitext(os.path.basename(pptx))[0].lower().replace(" ", "-")
    path = default_out(name, out)
    if os.path.exists(path) and not force:
        raise FileExistsError(f"{path} exists (use --force)")
    os.makedirs(os.path.dirname(path), exist_ok=True)
    prs = Presentation(pptx)
    notes = []
    W, H = prs.slide_width / EMU, prs.slide_height / EMU
    f = H / 7.5
    scheme, sfonts = _scheme(prs)
    big_col, small_col, fill_col, big_font, small_font = _usage(prs, scheme, sfonts)

    bg = scheme.get("lt1", "FFFFFF")
    body = (small_col.most_common(1)[0][0] if small_col else scheme.get("dk1", "000000"))
    if not _luma(body) < _luma(bg) - 0.4:
        body = scheme.get("dk1", "000000")
    weighted = Counter()
    for c, n in list(big_col.items()) + list(small_col.items()):
        weighted[c] += n
    for c, a in fill_col.items():
        weighted[c] += a * 40
    sat = [c for c, _ in weighted.most_common() if _saturated(c)]
    readable_sat = [c for c in sat if contrast(c, bg) >= 3]
    if sat and not readable_sat:
        notes.append(f"the brand colours {', '.join(sat[:3])} are too light on {bg}; darkened for text")
    accent = (readable_sat or sat or [scheme.get("accent1", "006CDC")])[0]
    accent = readable(accent, bg, body)
    warm = next((c for c in sat[1:] if _hue_dist(c, accent) > 40), None)
    if warm is None:
        warm = next((scheme[k] for k in ("accent2", "accent6", "accent4")
                     if k in scheme and _hue_dist(scheme[k], accent) > 40), "D9480F")
    warm = readable(warm, bg, body)
    title = next((c for c, _ in big_col.most_common() if contrast(c, bg) >= 3), accent)
    notes.append(f"colours from {'sample-slide usage' if weighted else 'the colour scheme'}: "
                 f"accent {accent}, warm {warm}, title {title}, body {body}")

    font_body = (small_font.most_common(1)[0][0] if small_font else sfonts.get("minor")) or "Arial"
    font_title = (big_font.most_common(1)[0][0] if big_font else sfonts.get("major")) or font_body
    notes.append(f"fonts: body {font_body!r}, titles {font_title!r} "
                 "(set [fonts] bold to a real bold face if the family has one)")
    from .settings import font_installed
    absent = [f for f in dict.fromkeys((font_body, font_title)) if not font_installed(f)]
    if absent:
        notes.append(f"not installed on this machine: {', '.join(absent)} - install them, or previews "
                     "will use substitutes")

    lay = _pick_layout(prs, layout)
    phs = {p.placeholder_format.idx: p for p in lay.placeholders}
    t = phs.get(0)
    margin_x = (t.left / EMU) if t is not None else 0.6 * f
    title_y = (t.top / EMU) if t is not None else 0.38 * f
    title_h = min(max((t.height / EMU) if t is not None else 1.15, 0.6), 1.6)
    body_ph = phs.get(1)
    body_top = (body_ph.top / EMU) if body_ph is not None else title_y + title_h + 0.2
    notes.append(f"content layout: {lay.name!r}; grid from its placeholders")

    grid = {"margin_x": round(margin_x, 2), "title_y": round(title_y, 2), "title_h": round(title_h, 2),
            "body_top": round(body_top, 2), "body_bottom": round(H - 1.8 * f, 2),
            "takeaway_y": round(H - 1.55 * f, 2), "source_y": round(H - 0.68 * f, 2), "gap": 0.3}
    tsize = _style_size(prs, "titleStyle")
    bsize = _style_size(prs, "bodyStyle")
    sizes = {"title": int(min(max(tsize or 30, 24), 32)), "body": int(min(max((bsize or 16) * 0.8, 14), 18))}

    chrome = {"page": "number", "title_bar": False}
    if _master_pictures(prs, lay):
        notes.append("the master/layout has pictures (logo?): the template draws them, chrome.logo left empty")
    else:
        logo = _repeated_logo(prs, os.path.dirname(path), name)
        if logo:
            chrome["logo"] = logo
            notes.append(f"logo: exported a picture repeated on the sample slides -> {os.path.basename(logo)}")

    data = {
        "name": name,
        "description": f"Derived from {os.path.basename(pptx)}",
        "slide": {"width": round(W, 3), "height": round(H, 3)},
        "fonts": {"regular": font_body, "bold": "", "title": font_title if font_title != font_body else "",
                  "files": []},
        "colors": {
            "background": bg, "title": title, "accent": accent, "warm": warm, "body": body,
            "muted": mix(body, bg, 0.45), "light": mix(body, bg, 0.6), "rule": mix(body, bg, 0.82),
            "box": mix(accent, bg, 0.9), "box_warm": mix(warm, bg, 0.9), "box_gray": mix(body, bg, 0.94),
            "panel": mix(body, bg, 0.97), "panel_line": mix(body, bg, 0.88), "rail": mix(body, bg, 0.85),
            "page_inactive": mix(body, bg, 0.7), "on_accent": bg if _luma(accent) < 0.6 else body,
            "table_header": accent, "table_row": mix(accent, bg, 0.9), "table_row_alt": bg,
        },
        "grid": grid,
        "sizes": sizes,
        "chrome": chrome,
    }
    if use_template:
        if copy:
            import shutil
            dst = os.path.join(os.path.dirname(path), f"{name}.pptx")
            if os.path.abspath(dst) != pptx:
                shutil.copyfile(pptx, dst)
                notes.append(f"template copied to {os.path.basename(dst)} (the theme folder is self-contained)")
            pptx = dst
        data["template"] = {"file": pptx, "content_layout": lay.name, "title_placeholder": False,
                            "keep_samples": False}
    data = _relpaths(data, path)
    with open(path, "w", encoding="utf-8") as fh:
        fh.write(dump_toml(data, f"# Theme derived from {os.path.basename(pptx)} by "
                                 "`create-presentation theme from-template`.\n# Check the colours and "
                                 "fonts, then: create-presentation theme preview " + path +
                                 "\n# Keys not listed here take the defaults (docs/themes.md)."))
    Theme(path)   # validate
    return path, notes
