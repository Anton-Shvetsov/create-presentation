"""The deck: slide factory, chrome (title, logo, source line, page indicator), speaker
notes, the speech file and the build step.

    from create_presentation import Deck, R

    deck = Deck(theme="blue", lang="en", logo="assets/logo.png")
    deck.title("Title", subtitle="Subtitle", meta=["Author et al. (2025), Paper"], speech="...")
    s = deck.content("Slide title", source="Author et al. (2025), §2", speech="...")
    s.text(s.body, "Some **bold** text")
    s.takeaway("The one line to remember")
    deck.references(["Author, A. (2025). *Paper title.* Journal."])
    deck.build("out")          # out/presentation.pptx, speech.md, .pdf, build/render/*.png

Relative paths (logo, images, template) are resolved against the folder of the script that
creates the Deck, so a deck builds the same from any working directory.
"""
import inspect
import os
import sys

from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.oxml.ns import qn
from pptx.util import Inches, Pt
from PIL import Image

from . import i18n
from .slide import Slide
from .template import clone_slide, find_shape, layout_by_name, emptiest_layout, replace_picture
from .text import R, paragraphs, plain, replace_text_keep_style, write_paragraphs, textbox
from .theme import Theme


class Deck:
    def __init__(self, theme="blue", lang="en", logo=None, template=None, wpm=None, labels=None,
                 colors=None, base_dir=None, require_sources=True, style=None, defaults=None):
        """theme: built-in name, path to a .toml, or a Theme. logo/template override the
        theme's. colors: {name: hex} overrides of the palette. style: overrides of any
        theme table ({"sizes": {"title": 28}, "grid": {...}}). defaults: default parameters
        per block type ({"card": {"tsize": 18}}). base_dir: folder for relative paths
        (default: the folder of the calling script). require_sources: warn about content
        slides without a source line."""
        if base_dir is None:
            caller = inspect.stack()[1].filename
            base_dir = os.path.dirname(os.path.abspath(caller)) if os.path.exists(caller) else os.getcwd()
        self.base_dir = base_dir
        over = {}
        from .theme import _merge
        if style:
            over = _merge(over, style)
        if logo is not None:
            over.setdefault("chrome", {})["logo"] = self.asset(logo) if logo else ""
        if template is not None:
            over.setdefault("template", {})["file"] = self.asset(template) if template else ""
        if colors:
            over["colors"] = dict(over.get("colors", {}), **colors)
        if isinstance(theme, str) and (theme.endswith(".toml") or "/" in theme or os.sep in theme):
            theme = os.path.join(base_dir, os.path.expanduser(theme))     # theme paths are relative to the deck
        self.theme = th = Theme(theme, over)
        th.lang = lang
        th.labels = i18n.labels(lang, th.labels_override, labels)
        self.wpm = wpm or th.labels["wpm"]
        self.block_defaults = _merge(th.raw.get("blocks") or {}, defaults or {})
        self.require_sources = require_sources

        if th.template.file:
            self.prs = Presentation(th.template.file)
            th.slide_w = self.prs.slide_width / 914400
            th.slide_h = self.prs.slide_height / 914400
            self._samples = list(self.prs.slides)
        else:
            self.prs = Presentation()
            self.prs.slide_width, self.prs.slide_height = Inches(th.slide_w), Inches(th.slide_h)
            self._samples = []
        self._blank = emptiest_layout(self.prs)
        self._content_layout = (layout_by_name(self.prs, th.template.content_layout)
                                if th.template.content_layout else self._blank)
        self.slides = []
        self.refs = []
        self._finished = False

    # ---- paths -------------------------------------------------------------------------
    def asset(self, path):
        """Absolute path of a file given relative to the deck script's folder."""
        p = os.path.expanduser(str(path))
        p = p if os.path.isabs(p) else os.path.normpath(os.path.join(self.base_dir, p))
        if not os.path.exists(p):
            raise FileNotFoundError(f"file not found: {p}")
        return p

    # ---- slide creation --------------------------------------------------------------
    def _new(self, layout=None):
        if self._finished:
            raise RuntimeError("the deck was already saved; create all slides before save()/build()")
        raw = self.prs.slides.add_slide(layout or self._blank)
        bg = self.theme.colors.get("background")
        if bg and bg != "FFFFFF" and not self.theme.template.file:
            fill = raw.background.fill
            fill.solid(); fill.fore_color.rgb = RGBColor.from_string(bg)
        return raw

    def _add(self, slide):
        self.slides.append(slide)
        return slide

    def title(self, title, subtitle=None, meta=(), speech="", notes=(), size=None):
        """The title slide: big title, subtitle, and meta lines (authors, sources, venue)."""
        th, g = self.theme, self.theme.grid
        raw = self._new()
        s = self._add(Slide(self, raw, "title", title, None, speech, notes))
        f = th.slide_h / 7.5
        if th.chrome.logo:
            self._logo(raw, th.chrome.logo_title_height)
        x = g.margin_x
        if th.chrome.title_bar:
            s.rect((x, 2.30 * f, 0.10, 1.95 * f), "accent")
            x += 0.35
        w = th.slide_w - x - g.margin_x - 1.5
        longest = max(len(t) for t in title.split("\n"))
        size = size or (th.sizes.title_slide if longest <= 40 else th.sizes.title_slide * 0.85
                        if longest <= 60 else th.sizes.title_slide * 0.72)
        s.text((x, 0.9 * f, w, 2.65 * f), [[R(t, color="title")] for t in title.split("\n")],
               size=size, font="title", anchor="bottom", ls=0.95, space=0)
        if subtitle:
            s.text((x, 3.62 * f, w, 1.2 * f), subtitle, size=th.sizes.subtitle, color="muted")
        if meta:
            s.text((x, 5.55 * f, th.slide_w - x - g.margin_x, 1.1 * f), list(meta),
                   size=th.sizes.meta, color="muted")
        return s

    def content(self, title, source=None, speech="", notes=(), layout=None, page=True, size=None):
        """A content slide with title, logo, source line and page indicator. Returns a Slide;
        place content in s.body (or s.full when there is no takeaway line).
        source: str or list of str (joined with ';'); the 'Source:' prefix is added."""
        th, g = self.theme, self.theme.grid
        lay = layout_by_name(self.prs, layout) if layout else self._content_layout
        raw = self._new(lay)
        s = self._add(Slide(self, raw, "content", title, source, speech, notes, page=page))
        if th.chrome.logo:
            self._logo(raw, th.chrome.logo_height)
        self._title(s, title, size)
        if source:
            self._source(s, source)
        return s

    def section(self, title, number=None, subtitle=None, speech="", notes=()):
        """A section divider: optional big number, the section title and a subtitle."""
        th, g = self.theme, self.theme.grid
        raw = self._new()
        s = self._add(Slide(self, raw, "section", title, None, speech, notes))
        f = th.slide_h / 7.5
        if th.chrome.logo:
            self._logo(raw, th.chrome.logo_height)
        x, w = g.margin_x, th.content_w
        if number is not None:
            s.text((x, 1.6 * f, w, 1.3 * f), [R(f"{number:02d}" if isinstance(number, int) else str(number),
                                               color="accent")], size=th.sizes.section * 2,
                   font="title", anchor="bottom")
        s.rect((x, 3.05 * f, 1.2, 0.06), "accent")
        s.text((x, 3.3 * f, w, 1.4 * f), [[R(t, color="body")] for t in title.split("\n")],
               size=th.sizes.section, font="title", ls=0.95, space=0)
        if subtitle:
            s.text((x, 4.75 * f, w, 1.0 * f), subtitle, size=th.sizes.subtitle, color="muted")
        return s

    def references(self, refs, title=None, size=None, speech="", notes=()):
        """A references slide (outside the page count). refs: markup strings
        ('Author (2025). *Title.* Venue.') or lists of runs. They are also listed at the
        end of speech.md."""
        th, g = self.theme, self.theme.grid
        title = title or th.labels["references"]
        raw = self._new()
        s = self._add(Slide(self, raw, "appendix", title, None, speech, notes))
        if th.chrome.logo:
            self._logo(raw, th.chrome.logo_height)
        self._title(s, title)
        size = size or (th.sizes.references if len(refs) <= 6 else th.sizes.references - 2)
        _, tf = textbox(raw, (g.margin_x, g.body_top, th.content_w, g.source_y - g.body_top))
        write_paragraphs(tf, th, [r if isinstance(r, str) else list(r) for r in refs], size,
                         space=16, ls=1.1)
        from .text import hanging
        for p in tf.paragraphs:
            hanging(p)
        self.refs += [plain(r if isinstance(r, str) else [r]) for r in refs]
        return s

    def closing(self, text=None, subtitle=None, speech="", notes=()):
        """A closing slide with one big centred line ('Thank you!' by default)."""
        th = self.theme
        raw = self._new()
        s = self._add(Slide(self, raw, "closing", text or th.labels["thanks"], None, speech, notes))
        f = th.slide_h / 7.5
        if th.chrome.logo:
            self._logo(raw, th.chrome.logo_title_height)
        s.text((th.grid.margin_x, 2.4 * f, th.content_w, 1.4 * f),
               [R(text or th.labels["thanks"], color="title")], size=th.sizes.title_slide,
               font="title", align="center", anchor="bottom")
        if subtitle:
            s.text((th.grid.margin_x, 3.95 * f, th.content_w, 1.0 * f), subtitle,
                   size=th.sizes.subtitle, color="muted", align="center")
        return s

    def blank(self, layout=None, title="", speech="", notes=(), page=False):
        """An empty slide (optionally on a named template layout) for free-form content."""
        raw = self._new(layout_by_name(self.prs, layout) if layout else None)
        return self._add(Slide(self, raw, "content", title, None, speech, notes, page=page))

    def clone(self, sample, text=None, delete=(), images=None, title="", speech="", notes=(),
              page=False):
        """Copy a designed sample slide of the template (1-based number) and edit it:
        text={shape name: str or lines} keeps the designer's formatting, images={shape
        name: file} replaces pictures in their frames, delete=[shape names]. Shape names
        come from `create-presentation inspect TEMPLATE.pptx`."""
        if not self._samples:
            raise ValueError("clone() needs a template: Deck(template=...) or [template] file in the theme")
        src = self._samples[sample - 1]
        raw = clone_slide(self.prs, src)
        for name in delete:
            sh = find_shape(raw, name)
            sh._element.getparent().remove(sh._element)
        for name, value in (text or {}).items():
            replace_text_keep_style(find_shape(raw, name), value)
        for name, path in (images or {}).items():
            replace_picture(raw, find_shape(raw, name), self.asset(path))
        return self._add(Slide(self, raw, "clone", title or f"slide {len(self.slides) + 1}", None,
                               speech, notes, page=page))

    # ---- chrome ----------------------------------------------------------------------
    def _logo(self, raw, h):
        th = self.theme
        w0, h0 = Image.open(th.chrome.logo).size
        raw.shapes.add_picture(th.chrome.logo, Inches(th.slide_w - 0.55 - h * w0 / h0), Inches(0.30),
                               height=Inches(h))

    def _title(self, s, title, size=None):
        th, g = self.theme, self.theme.grid
        lines = title.split("\n")
        size = size or (th.sizes.title if max(map(len, lines)) <= 52 else th.sizes.title * 0.87)
        ph = s.raw.shapes.title if th.template.title_placeholder else None
        if ph is not None:
            ph.text_frame.text = title
            return
        right = 1.9 if th.chrome.logo else 0
        s.text((g.margin_x, g.title_y, th.slide_w - 2 * g.margin_x - right, g.title_h),
               [[R(t, color="title")] for t in lines], size=size, font="title", ls=0.95, space=0)

    def _source(self, s, source):
        th, g = self.theme, self.theme.grid
        L = th.labels
        many = isinstance(source, (list, tuple))
        txt = ";  ".join(source) if many else source
        if th.chrome.source_prefix and not any(txt.startswith(p) for p in (L["source"], L["sources"])):
            txt = f"{L['sources'] if many else L['source']}: {txt}"
        idx = th.template.source_placeholder
        if idx is not None and idx >= 0:
            ph = next((p for p in s.raw.placeholders if p.placeholder_format.idx == idx), None)
            if ph is not None:
                ph.text_frame.text = txt
                return
        right = 2.3 if th.chrome.page != "none" else 0
        s.text((g.margin_x, g.source_y, th.slide_w - 2 * g.margin_x - right, 0.40), txt,
               size=th.sizes.source, color="light", anchor="bottom")

    def _page(self, s, n, total):
        th = self.theme
        style = th.chrome.page
        if style == "none":
            return
        W, H = th.slide_w, th.slide_h
        if style == "number":
            s.text((W - th.grid.margin_x - 1.2, th.grid.source_y, 1.2, 0.40),
                   [R(str(n), color="muted")], size=th.sizes.source + 1, align="right", anchor="bottom")
            return
        # "blocks": three fixed number slots per block of three, a thumb under the current page
        step, xc, rail_y = 0.28, W - 0.90, H - 0.46
        slots = [xc - step, xc, xc + step]
        start = ((n - 1) // 3) * 3 + 1
        s.line(slots[0] - 0.16, rail_y, slots[2] + 0.16, rail_y, color="rail", width=0.75)
        for sx, k in zip(slots, range(start, start + 3)):
            if k > total:
                continue
            cur = k == n
            s.text((sx - 0.18, H - 0.80, 0.36, 0.30),
                   [R(str(k), color="accent" if cur else "page_inactive", bold=cur)], size=10,
                   align="center", anchor="middle")
        cx = slots[(n - 1) % 3]
        s.line(cx - 0.095, rail_y, cx + 0.095, rail_y, color="accent", width=2.25)

    # ---- output ----------------------------------------------------------------------
    def _finish(self):
        if self._finished:
            return
        counted = [s for s in self.slides if s.kind != "appendix"]
        total = len(counted)
        for n, s in enumerate(counted, 1):
            if s.page:
                self._page(s, n, total)
        for s in self.slides:
            self._notes(s)
            self._drop_empty_placeholders(s)
        if not self.theme.template.keep_samples:
            self._drop_samples()
        self._finished = True

    def _notes(self, s):
        body = s.speech.strip()
        if s.notes_sources:
            body += f"\n\n{self.theme.labels['notes_sources']}:\n" + "\n".join("- " + x for x in s.notes_sources)
        if body:
            s.raw.notes_slide.notes_text_frame.text = body

    @staticmethod
    def _drop_empty_placeholders(s):
        for ph in list(s.raw.placeholders):
            el = ph._element
            if el.tag == qn("p:sp") and not (ph.has_text_frame and ph.text_frame.text.strip()):
                el.getparent().remove(el)

    def _drop_samples(self):
        if not self._samples:
            return
        lst = self.prs.slides._sldIdLst
        drop = {id(s.part) for s in self._samples}
        for sldId in list(lst):
            if id(self.prs.part.related_part(sldId.rId)) in drop:
                self.prs.part.drop_rel(sldId.rId)
                lst.remove(sldId)
        self._samples = []
        self.prs.part.rename_slide_parts([s.rId for s in lst])

    def save(self, path):
        """Write the .pptx (speech goes into the slide notes)."""
        self._finish()
        path = os.path.abspath(path)
        os.makedirs(os.path.dirname(path), exist_ok=True)
        self.prs.save(path)
        return path

    def speech_markdown(self):
        L = self.theme.labels
        words = self.word_count()
        out = [f"# {L['script']}", "",
               L["estimate"].format(words=words, minutes=words / self.wpm, wpm=self.wpm), ""]
        for i, s in enumerate(self.slides, 1):
            if s.speech.strip():
                out += [f"## {i}. {s.title.replace(chr(10), ' ')}", "", s.speech.strip(), ""]
        if self.refs:
            out += [f"## {L['references']}", ""] + [f"- {r}" for r in self.refs] + [""]
        return "\n".join(out)

    def word_count(self):
        return sum(len(s.speech.split()) for s in self.slides)

    def write_speech(self, path):
        with open(path, "w", encoding="utf-8") as f:
            f.write(self.speech_markdown())
        return path

    def warnings(self):
        out = [f"font {f!r} is not installed here; renderers will substitute it "
               "(install it, or change [fonts] in the theme)" for f in self.theme.missing_fonts()]
        any_speech = any(s.speech.strip() for s in self.slides)
        for i, s in enumerate(self.slides, 1):
            if self.require_sources and s.kind == "content" and s.page and not s.source:
                out.append(f"slide {i} ({s.title!r}) has no source line")
            if any_speech and s.kind in ("content", "title") and not s.speech.strip():
                out.append(f"slide {i} ({s.title!r}) has no speech")
        return out

    def build(self, out_dir=".", name="presentation", render=None, backend=None, png=True):
        """Write NAME.pptx and speech.md into out_dir, then render NAME.pdf and PNG previews
        (out_dir/build/render/slide-NN.png). Rendering is skipped with render=False, the
        command-line flag --no-render, or CREATE_PRESENTATION_BACKEND=none. --backend NAME
        on the command line picks the renderer (auto, libreoffice, powerpoint)."""
        out_dir = os.path.join(self.base_dir, out_dir) if not os.path.isabs(out_dir) else out_dir
        argv = sys.argv[1:]
        if render is None:
            render = "--no-render" not in argv
        if backend is None and "--backend" in argv:
            backend = argv[argv.index("--backend") + 1]
        pptx = self.save(os.path.join(out_dir, name + ".pptx"))
        speech = self.write_speech(os.path.join(out_dir, "speech.md"))
        words = self.word_count()
        print(f"pptx:   {pptx}  ({len(self.slides)} slides)")
        print(f"speech: {speech}  ({words} words, ~{words / self.wpm:.1f} min)")
        for w in self.warnings():
            print(f"warning: {w}")
        result = {"pptx": pptx, "speech": speech, "pdf": None, "png": []}
        if render:
            from .render import render as do_render
            r = do_render(pptx, out_dir, backend=backend, png=png, font_files=self.theme.font_files)
            result.update(pdf=r["pdf"], png=r["png"])
        return result
