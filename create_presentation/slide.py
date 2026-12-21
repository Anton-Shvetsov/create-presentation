"""A slide and everything you can put on it.

Every method takes a box ``(x, y, w, h)`` in inches (see geometry.py) and colours as
palette names of the theme ('accent', 'warm', 'muted', 'box', ...) or hex values.
``s.body`` is the content band (above the takeaway line), ``s.full`` the band down to
the source line, for slides without a takeaway.

Low-level:  text, bullets, rect, oval, line, arrow, image, table, equation, placeholder
Elements:   card, panel, stats, steps, numbered, bubble, mixer, badge, caption, takeaway
Escape hatch: ``s.raw`` is the python-pptx slide.
"""
import os

from PIL import Image
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_CONNECTOR, MSO_SHAPE
from pptx.oxml.ns import qn
from pptx.util import Emu, Inches, Pt

from . import geometry
from .mathml import block_paragraph
from .text import (R, anchor_of, align_of, paragraphs, textbox, write_paragraphs,
                   write_runs)

# A tone is (fill, title colour) of a card or panel.
TONES = {
    "accent": ("box", "accent"),
    "warm": ("box_warm", "warm"),
    "gray": ("box_gray", "body"),
    "panel": ("panel", "body"),
    "plain": (None, "accent"),
    "solid": ("accent", "on_accent"),
}


def _plain_style(shape):
    """Drop the theme style reference (LibreOffice would draw its shadow)."""
    st = shape._element.find(qn("p:style"))
    if st is not None:
        shape._element.remove(st)
    return shape


class Slide:
    def __init__(self, deck, raw, kind="content", title="", source=None, speech="", notes=(),
                 page=None):
        self.deck, self.raw, self.kind = deck, raw, kind
        self.th = deck.theme
        self.title = title
        self.source = source
        self.speech = speech or ""
        self.notes_sources = list(notes or ())
        self.page = page          # draw the page indicator on this slide (decided at save)
        g = self.th.grid
        self.body = (g.margin_x, g.body_top, self.th.content_w, g.body_bottom - g.body_top)
        self.full = (g.margin_x, g.body_top, self.th.content_w, g.source_y - 0.25 - g.body_top)

    @property
    def shapes(self):
        return self.raw.shapes

    # ---- boxes -----------------------------------------------------------------------
    def cols(self, n=2, gap=None, widths=None, box=None):
        return geometry.cols(box or self.body, n, self.th.grid.gap if gap is None else gap, widths)

    def rows(self, n=2, gap=None, heights=None, box=None):
        return geometry.rows(box or self.body, n, self.th.grid.gap if gap is None else gap, heights)

    def grid(self, ncols, nrows, gap=None, box=None):
        return geometry.grid(box or self.body, ncols, nrows, self.th.grid.gap if gap is None else gap)

    # ---- text ------------------------------------------------------------------------
    def text(self, box, content, size=None, color="body", align="left", anchor=None, ls=None,
             font=None, bold=False, italic=False, space=6, head_color="accent",
             bullet_color="accent", margins=0.0):
        """Text in a box. `content`: markup string, runs, or a list of paragraphs
        (see text.py). Lines starting with '- ' become bullets, '## ' subheads."""
        _, tf = textbox(self.raw, box, anchor=anchor, margins=margins)
        write_paragraphs(tf, self.th, content, size or self.th.sizes.body, color=color,
                         align=align, space=space, ls=ls, font=font, bold=bold, italic=italic,
                         head_color=head_color, bullet_color=bullet_color)
        return tf

    def bullets(self, box, items, size=None, color="body", space=10, anchor=None,
                bullet_color="accent", ls=None):
        """A bulleted list; each item is a markup string or a list of runs."""
        _, tf = textbox(self.raw, box, anchor=anchor)
        write_paragraphs(tf, self.th, list(items), size or self.th.sizes.body + 1, color=color,
                         space=space, ls=ls, bullet_color=bullet_color, force_bullets=True)
        return tf

    def caption(self, box, content, size=None, color="light", align="center", anchor=None):
        return self.text(box, content, size=size or self.th.sizes.caption, color=color,
                         align=align, anchor=anchor)

    def takeaway(self, content, size=None, box=None):
        """The one closing line of a slide, on the theme's takeaway line."""
        g = self.th.grid
        box = box or (g.margin_x, g.takeaway_y, self.th.content_w, 0.6)
        return self.text(box, content, size=size or self.th.sizes.takeaway, anchor="middle")

    # ---- shapes ----------------------------------------------------------------------
    def _fill_line(self, sh, fill, line, line_w, dash):
        if fill is None:
            sh.fill.background()
        else:
            sh.fill.solid(); sh.fill.fore_color.rgb = RGBColor.from_string(self.th.color(fill))
        if line is None:
            sh.line.fill.background()
        else:
            sh.line.color.rgb = RGBColor.from_string(self.th.color(line)); sh.line.width = Pt(line_w)
            if dash:
                sh.line.dash_style = 4

    def rect(self, box, fill="box", line=None, rounded=False, radius=0.08, line_w=1.0, dash=False):
        x, y, w, h = box
        kind = MSO_SHAPE.ROUNDED_RECTANGLE if rounded else MSO_SHAPE.RECTANGLE
        sh = self.shapes.add_shape(kind, Inches(x), Inches(y), Inches(w), Inches(h))
        if rounded:
            sh.adjustments[0] = min(0.5, radius / max(min(w, h), 1e-6))
        self._fill_line(sh, fill, line, line_w, dash)
        sh.text_frame.text = ""
        return _plain_style(sh)

    def oval(self, cx, cy, d, fill="accent", line=None, line_w=1.0):
        sh = self.shapes.add_shape(MSO_SHAPE.OVAL, Inches(cx - d / 2), Inches(cy - d / 2),
                                   Inches(d), Inches(d))
        self._fill_line(sh, fill, line, line_w, False)
        return _plain_style(sh)

    def line(self, x1, y1, x2, y2, color="muted", width=1.25, arrow=False, dash=False):
        ln = self.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, Inches(x1), Inches(y1),
                                       Inches(x2), Inches(y2))
        _plain_style(ln)
        ln.line.color.rgb = RGBColor.from_string(self.th.color(color)); ln.line.width = Pt(width)
        if dash:
            ln.line.dash_style = 4
        if arrow:
            x = ln.line._get_or_add_ln()
            x.append(x.makeelement(qn("a:tailEnd"), {"type": "triangle", "w": "med", "len": "med"}))
        return ln

    def arrow(self, x1, y1, x2, y2, color="accent", width=1.75, label=None, label_size=12, dash=False):
        ln = self.line(x1, y1, x2, y2, color=color, width=width, arrow=True, dash=dash)
        if label:
            self.text((min(x1, x2) - 0.4, min(y1, y2) - 0.40, abs(x2 - x1) + 0.8, 0.32),
                      [R(label, color=color)], size=label_size, align="center")
        return ln

    def panel(self, box, tone="gray", radius=0.08, line=None):
        """A rounded background plate in one of the tones (accent, warm, gray, panel)."""
        return self.rect(box, TONES[tone][0], line=line, rounded=True, radius=radius)

    def badge(self, cx, cy, n, d=0.52, fill="accent", color="on_accent", size=18):
        """A filled circle with a number or a short label."""
        self.oval(cx, cy, d, fill)
        self.text((cx - d / 2, cy - d / 2, d, d), [R(str(n), color=color, bold=True)], size=size,
                  align="center", anchor="middle")

    # ---- pictures --------------------------------------------------------------------
    def image(self, box, path, caption=None, fit="contain", caption_size=None, caption_h=0.4,
              align="center"):
        """A picture in `box`. fit='contain' keeps it whole, 'cover' fills the box and crops.
        With a caption, the bottom `caption_h` of the box holds it. Returns the picture box."""
        path = self.deck.asset(path)
        x, y, w, h = box
        if caption:
            h -= caption_h
        iw, ih = Image.open(path).size
        if fit == "cover":
            pic = self.shapes.add_picture(path, Inches(x), Inches(y), Inches(w), Inches(h))
            ar_img, ar_box = iw / ih, w / h
            if ar_img > ar_box:
                c = (1 - ar_box / ar_img) / 2; pic.crop_left = pic.crop_right = c
            else:
                c = (1 - ar_img / ar_box) / 2; pic.crop_top = pic.crop_bottom = c
            px, py, pw, ph = x, y, w, h
        else:
            pw = w; ph = pw * ih / iw
            if ph > h:
                ph = h; pw = ph * iw / ih
            px = {"left": x, "right": x + w - pw}.get(align, x + (w - pw) / 2)
            py = y + (h - ph) / 2
            self.shapes.add_picture(path, Inches(px), Inches(py), Inches(pw), Inches(ph))
        if caption:
            self.caption((x, py + ph + 0.08, w, caption_h - 0.08), caption,
                         size=caption_size or self.th.sizes.caption + 1, color="muted")
        return (px, py, pw, ph)

    def placeholder(self, box, note):
        """A dashed frame for a picture that is still to come."""
        self.rect(box, "box_gray", line="light", dash=True)
        self.text(box, [R("{ " + note + " }", color="muted", italic=True)], size=13,
                  align="center", anchor="middle")

    # ---- cards and elements ------------------------------------------------------------
    def card(self, box, title=None, body=None, tone="accent", fill=None, color=None, tsize=16,
             bsize=13, align="left", anchor="top", pad=0.18, line=None, body_color="body"):
        """A rounded plate with a bold title and optional body text."""
        f, c = TONES[tone]
        f = fill if fill is not None else f
        c = color or c
        if f is not None or line is not None:
            self.rect(box, f, line=line, rounded=True)
        x, y, w, h = box
        _, tf = textbox(self.raw, (x + pad, y + pad * 0.8, w - 2 * pad, h - 1.6 * pad), anchor=anchor)
        paras = []
        if title:
            paras.append(("title", title))
        if body is not None:
            for kind, lvl, runs in paragraphs(body):
                paras.append(((kind, lvl), runs))
        first = True
        for key, val in paras:
            p = tf.paragraphs[0] if first else tf.add_paragraph()
            first = False
            p.alignment = align_of(align)
            if key == "title":
                runs = [R(val, bold=True, color=c)] if isinstance(val, str) else val
                write_runs(p, self.th, runs, tsize, color=c, bold=True)
                p.space_after = Pt(4 if body is not None else 0)
            else:
                kind, lvl = key
                if kind == "bullet":
                    from .text import set_bullet
                    set_bullet(p, self.th, lvl, c)
                write_runs(p, self.th, val, bsize, color=body_color, bold=(kind == "head"))
                p.space_after = Pt(3)
        return tf

    def stats(self, box, items, value_size=38, label_size=15, value_w=None, direction="rows",
              color="accent"):
        """Big numbers with labels: items are (value, label) or (value, label, colour).
        direction='rows' stacks them (value left of label); 'cols' puts them side by side
        (value above label)."""
        n = len(items)
        x, y, w, h = box
        for i, it in enumerate(items):
            v, label = it[0], it[1]
            c = it[2] if len(it) > 2 else color
            if direction == "rows":
                rh = h / n
                vw = value_w or w * 0.36
                self.text((x, y + i * rh, vw, rh * 0.8), [R(v, bold=True, color=c)], size=value_size,
                          anchor="middle")
                self.text((x + vw, y + i * rh, w - vw, rh * 0.8), label, size=label_size,
                          anchor="middle")
            else:
                cx, _, cw, _ = geometry.cols(box, n, self.th.grid.gap)[i]
                vh = value_size / 72 * 1.35
                self.text((cx, y, cw, vh), [R(v, bold=True, color=c)], size=value_size)
                self.text((cx, y + vh + 0.05, cw, h - vh - 0.05), label, size=label_size)

    def steps(self, box, items, tone="accent", gap=0.6, tsize=16, bsize=12, arrow_color="accent",
              align="center", anchor="middle"):
        """A row of cards joined by arrows. items: 'title' or (title, subtitle).
        Returns the card boxes, for further annotation."""
        x, y, w, h = box
        out = geometry.cols(box, len(items), gap)
        for i, (bx, by, bw, bh) in enumerate(out):
            t, sub = (items[i], None) if isinstance(items[i], str) else items[i]
            self.card((bx, by, bw, bh), t, [[R(sub, color="muted")]] if sub else None, tone=tone,
                      tsize=tsize, bsize=bsize, align=align, anchor=anchor)
            if i < len(out) - 1:
                self.arrow(bx + bw + 0.06, by + bh / 2, bx + bw + gap - 0.06, by + bh / 2,
                           color=arrow_color)
        return out

    def numbered(self, box, items, size=19, d=0.52, color="accent"):
        """A numbered list with round badges; each item is a markup string or runs."""
        x, y, w, h = box
        rh = h / len(items)
        for i, it in enumerate(items):
            cy = y + i * rh + rh / 2
            self.badge(x + d / 2, cy, i + 1, d=d, fill=color)
            self.text((x + d + 0.25, cy - rh / 2, w - d - 0.25, rh), it, size=size, anchor="middle")

    def bubble(self, box, who, says, user=True, size=14, tag=None):
        """A chat message: grey for the user, warm for the assistant."""
        x, y, w, h = box
        self.rect(box, "box_gray" if user else "box_warm", rounded=True, radius=0.14)
        _, tf = textbox(self.raw, (x + 0.20, y + 0.14, w - 0.40, h - 0.26))
        head = [R(who + "  ", bold=True, color="muted" if user else "warm")]
        if tag:
            head.append(R(tag, color="warm", size=size - 3))
        p = tf.paragraphs[0]
        write_runs(p, self.th, head, size - 2); p.space_after = Pt(3)
        p = tf.add_paragraph()
        write_runs(p, self.th, [R(says)] if isinstance(says, str) else says, size, italic=not user)
        p.line_spacing = 1.05

    def mixer(self, box, channels, label_size=12, panel=True, caption=None):
        """A mixing desk: one fader per channel. channels: dicts with `label` and `value`
        (0..1), optional `color` and `ghost` (an earlier value, drawn dashed with an arrow)."""
        x, y, w, h = box
        if panel:
            self.rect(box, "panel", line="panel_line", rounded=True, radius=0.12)
        step = w / len(channels)
        for i, ch in enumerate(channels):
            self._fader(x + step * (i + 0.5), y + 0.28, h - 0.95, ch["value"], ch.get("label", ""),
                        color=ch.get("color", "accent"), ghost=ch.get("ghost"), label_size=label_size)
        if caption:
            self.caption((x, y + h + 0.05, w, 0.3), caption)

    def _fader(self, cx, y, h, value, label, color="accent", ghost=None, label_size=12, knob_w=0.46):
        tw = 0.07
        self.rect((cx - tw / 2, y, tw, h), "rail", rounded=True, radius=0.03)
        ky = y + (1 - value) * h
        self.rect((cx - tw / 2, ky, tw, y + h - ky), color, rounded=True, radius=0.03)
        if ghost is not None:
            gy = y + (1 - ghost) * h
            self.rect((cx - knob_w / 2, gy - 0.09, knob_w, 0.18), None, line="light", rounded=True,
                      radius=0.05, dash=True)
            if abs(gy - ky) > 0.35:
                dy = 0.14 if ky < gy else -0.14
                self.line(cx + knob_w / 2 + 0.10, gy - dy, cx + knob_w / 2 + 0.10, ky + dy,
                          color=color, width=1.5, arrow=True)
        self.rect((cx - knob_w / 2, ky - 0.09, knob_w, 0.18), "background", line=color, rounded=True,
                  radius=0.05, line_w=1.75)
        self.line(cx - knob_w / 2 + 0.08, ky, cx + knob_w / 2 - 0.08, ky, color=color, width=1.25)
        if label:
            self.text((cx - 0.75, y + h + 0.12, 1.5, 0.55), label.split("\n"), size=label_size,
                      align="center", ls=0.95, space=0)

    # ---- tables ----------------------------------------------------------------------
    def table(self, box, rows, widths=None, size=14, row_h=0.4, style="zebra", header=True,
              align=None):
        """A table. rows: lists of cells; a cell is a markup string, a list of runs (inline
        equations allowed), (text, colour) or {text, color} for a highlighted cell. style: 'zebra' (filled
        header, banded rows) or 'lines' (bold header, thin rules, no fills). `widths` are
        relative column weights; `align` a per-column list ('left', 'center', 'right')."""
        x, y, w, _ = box
        nr, nc = len(rows), max(len(r) for r in rows)
        shape = self.shapes.add_table(nr, nc, Inches(x), Inches(y), Inches(w), Inches(row_h * nr))
        t = shape.table
        tblPr = t._tbl.find(qn("a:tblPr"))
        tblPr.set("firstRow", "0"); tblPr.set("bandRow", "0")
        sid = tblPr.find(qn("a:tableStyleId"))
        if sid is None:
            sid = tblPr.makeelement(qn("a:tableStyleId"), {}); tblPr.append(sid)
        sid.text = "{2D5ABB26-0587-4C30-8999-92F81FD0307C}"       # "No Style, No Grid"
        widths = widths or [1] * nc
        for ci, k in enumerate(widths):
            t.columns[ci].width = Emu(int(Inches(w) * k / sum(widths)))
        for ri in range(nr):
            t.rows[ri].height = Inches(row_h)
        align = align or (["left"] + ["center"] * (nc - 1))
        for ri, row in enumerate(rows):
            is_head = header and ri == 0
            for ci in range(nc):
                val = row[ci] if ci < len(row) else ""
                c = t.cell(ri, ci)
                if style == "zebra":
                    fill = "table_header" if is_head else ("table_row" if (ri - header) % 2 == 0
                                                           else "table_row_alt")
                    c.fill.solid(); c.fill.fore_color.rgb = RGBColor.from_string(self.th.color(fill))
                    ink = "on_accent" if is_head else "body"
                else:
                    c.fill.background()
                    ink = "accent" if is_head else "body"
                    _cell_border(c, "B", self.th.color("rule" if not is_head else "body"),
                                 1.0 if not is_head else 1.25)
                c.vertical_anchor = anchor_of("middle")
                c.margin_left = Inches(0.1); c.margin_right = Inches(0.08)
                c.margin_top = Inches(0.03); c.margin_bottom = Inches(0.03)
                hi = None
                if isinstance(val, tuple) and len(val) == 2 and isinstance(val[1], str):
                    val, hi = val
                elif isinstance(val, dict):                 # deck files: {text: ..., color: ...}
                    val, hi = str(val.get("text", "")), val.get("color")
                elif isinstance(val, (int, float)):
                    val = str(val)
                write_paragraphs(c.text_frame, self.th, val, size, color=hi or ink,
                                 align=align[ci], bold=is_head or hi is not None, space=2)
        return shape

    # ---- equations -------------------------------------------------------------------
    def equation(self, box, expr, fallback=None, size=20, align="left", color="body", picture=True):
        """A native, editable Office equation built with mathml.py (a list = several lines).
        With matplotlib installed, a rendered picture is stored as the fallback, so
        LibreOffice and other viewers show the formula too; PowerPoint shows the editable one.
        `expr` may also be raw OMML (str) with a plain-text `fallback`."""
        import tempfile
        from .mathml import latex_png, m, raw, wrap_alternate
        items = expr if isinstance(expr, list) else [expr]
        exprs = [raw(e, "", fallback or "") if isinstance(e, str) and e.lstrip().startswith("<m:") else m(e)
                 for e in items]
        tb, tf = textbox(self.raw, box)
        txBody = tf._txBody
        for p in txBody.findall(qn("a:p")):
            txBody.remove(p)
        al = {"left": "l", "center": "ctr", "right": "r"}[align]
        ink = self.th.color(color)
        for e in exprs:
            txBody.append(block_paragraph(e.omml, fallback if fallback and len(exprs) == 1 else e.text,
                                          size, al, color=ink))
        if not picture or not all(e.latex for e in exprs):
            return tf
        with tempfile.TemporaryDirectory() as tmp:
            parts = []
            for i, e in enumerate(exprs):
                pth = os.path.join(tmp, f"eq{i}.png")
                dims = latex_png(e.latex, pth, size, ink)
                if dims is None:
                    return tf
                parts.append((pth, dims))
            path, (w, h) = _stack(parts, tmp, align, gap=size / 72 * 0.6)
            x, y, bw, bh = box
            k = min(1.0, bw / w, bh / h)
            w, h = w * k, h * k
            px = {"left": x, "right": x + bw - w}.get(align, x + (bw - w) / 2)
            pic = self.shapes.add_picture(path, Inches(px), Inches(y), Inches(w), Inches(h))
        pic._element.nvPicPr.cNvPr.set("descr", "; ".join(e.text for e in exprs))
        wrap_alternate(tb._element, pic._element)
        return tf


def _stack(parts, tmp, align, gap):
    """One picture from several equation pictures stacked vertically."""
    if len(parts) == 1:
        return parts[0]
    ims = [Image.open(p) for p, _ in parts]
    dpi = ims[0].width / parts[0][1][0]
    g = int(gap * dpi)
    W = max(im.width for im in ims)
    H = sum(im.height for im in ims) + g * (len(ims) - 1)
    out = Image.new("RGBA", (W, H), (0, 0, 0, 0))
    y = 0
    for im in ims:
        x = {"left": 0, "right": W - im.width}.get(align, (W - im.width) // 2)
        out.paste(im, (x, y))
        y += im.height + g
    path = os.path.join(tmp, "eq.png")
    out.save(path)
    return path, (W / dpi, H / dpi)


def _cell_border(cell, side, color, width_pt):
    tcPr = cell._tc.get_or_add_tcPr()
    tag = qn(f"a:ln{side}")
    old = tcPr.find(tag)
    if old is not None:
        tcPr.remove(old)
    ln = tcPr.makeelement(tag, {"w": str(int(width_pt * 12700)), "cmpd": "sng"})
    sf = ln.makeelement(qn("a:solidFill"), {})
    sf.append(sf.makeelement(qn("a:srgbClr"), {"val": color}))
    ln.append(sf)
    # schema order: lnL, lnR, lnT, lnB, ..., then the cell fill
    order = ["L", "R", "T", "B"]
    later = [qn(f"a:ln{s}") for s in order[order.index(side) + 1:]] + \
        [qn(f"a:{f}") for f in ("noFill", "solidFill", "gradFill", "blipFill", "pattFill", "grpFill")]
    nxt = next((ch for ch in tcPr if ch.tag in later), None)
    (nxt.addprevious(ln) if nxt is not None else tcPr.append(ln))
