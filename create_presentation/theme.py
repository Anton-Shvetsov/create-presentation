"""Themes: every visual decision of a deck (colours, fonts, grid, sizes, chrome, template)
lives in a TOML file, so the same deck script can be rebuilt in another style.

A theme is found by name (``"blue"``) in the built-in ``themes/`` folder and in the
folders listed in the ``theme_dirs`` setting, or by path (``"brand/theme.toml"``).
``extends = "blue"`` inherits everything from another theme. Paths inside a theme
(logo, template) are relative to the theme file. Font files are given by *file name* and
looked up in the font folders of the current machine (see ``settings.py``).

The full list of keys with their defaults is ``DEFAULTS`` below; docs/themes.md explains
each of them.
"""
import copy
import os
import re
from types import SimpleNamespace

import tomllib

from . import settings as _settings

BUILTIN_DIR = os.path.join(os.path.dirname(os.path.abspath(__file__)), "themes")

DEFAULTS = {
    "name": "default",
    "description": "",
    "slide": {"width": 13.333, "height": 7.5},
    # Font family names as the office application sees them. `bold` is a separate bold
    # face (e.g. "Avenir Next Demi Bold"); leave it empty to use synthetic bold.
    # `files` are font file names handed to LibreOffice when it renders the deck.
    # [fonts.macos], [fonts.windows], [fonts.linux] override any of these per platform.
    "fonts": {"regular": "Arial", "bold": "", "title": "", "files": []},
    "colors": {
        "background": "FFFFFF",
        "title": "006CDC",
        "accent": "006CDC",
        "warm": "D9480F",
        "body": "1A1A19",
        "muted": "6A6A6A",
        "light": "9A9A9A",
        "rule": "D6D6D6",
        "box": "E8F1FC",
        "box_warm": "FDEBE3",
        "box_gray": "F1F1F1",
        "panel": "F7F8FA",
        "panel_line": "E3E6EB",
        "rail": "DCDCDC",
        "page_inactive": "B7B7B7",
        "on_accent": "FFFFFF",
        "table_header": "006CDC",
        "table_row": "E8F1FC",
        "table_row_alt": "FFFFFF",
    },
    # Inches. The body band runs from body_top to body_bottom; the closing line of a
    # slide sits on takeaway_y, the source line on source_y.
    "grid": {"margin_x": 0.60, "title_y": 0.38, "title_h": 1.15, "body_top": 1.75,
             "body_bottom": 5.70, "takeaway_y": 5.95, "source_y": 6.82, "gap": 0.30},
    "sizes": {"title": 30, "title_slide": 44, "subtitle": 22, "meta": 13, "section": 40,
              "body": 16, "takeaway": 19, "source": 10, "caption": 11, "references": 15},
    "chrome": {
        "logo": "",              # image file; shown top right on every slide
        "logo_height": 0.62,
        "logo_title_height": 0.80,
        "page": "blocks",        # blocks | number | none
        "title_bar": True,       # accent bar left of the title on the title slide
        "source_prefix": True,   # prepend "Source:" / "Источник:" to source lines
    },
    "template": {
        "file": "",              # a .pptx whose masters, layouts and sample slides are used
        "content_layout": "",    # layout name for content slides ("" = the emptiest layout)
        "title_placeholder": False,   # put content titles into the layout's title placeholder
        "source_placeholder": -1,     # placeholder idx for the source line (-1 = draw it)
        "keep_samples": False,   # keep the template's own sample slides in the output
    },
    "labels": {},                # override language labels, see i18n.py
    "blocks": {},                # default parameters per block type, e.g. [blocks.card] tsize = 18
}

PATH_KEYS = (("chrome", "logo"), ("template", "file"))
PLATFORMS = ("macos", "windows", "linux")


def _merge(base, over):
    out = copy.deepcopy(base)
    for k, v in over.items():
        if isinstance(v, dict) and isinstance(out.get(k), dict):
            out[k] = _merge(out[k], v)
        else:
            out[k] = copy.deepcopy(v)
    return out


def theme_dirs():
    return _settings.Settings().theme_dirs() + [BUILTIN_DIR]


def builtin_themes():
    """Names of the themes found in the theme folders (configured ones first)."""
    names = []
    for d in theme_dirs():
        for f in sorted(os.listdir(d)):
            if f.endswith(".toml") and f[:-5] not in names:
                names.append(f[:-5])
    return names


def find_theme(spec, base_dir=None):
    """Path of a theme given by name or by path."""
    if spec.endswith(".toml") or "/" in spec or os.sep in spec:
        p = os.path.expanduser(spec)
        if not os.path.isabs(p):
            p = os.path.join(base_dir or os.getcwd(), p)
        if os.path.isfile(p):
            return os.path.abspath(p)
        raise FileNotFoundError(f"theme file not found: {p}")
    for d in theme_dirs():
        p = os.path.join(d, spec + ".toml")
        if os.path.isfile(p):
            return p
    raise FileNotFoundError(f"theme {spec!r} not found; available: {', '.join(builtin_themes())}")


def _absolutize(data, base_dir):
    for sect, key in PATH_KEYS:
        v = data.get(sect, {}).get(key)
        if v:
            v = os.path.expanduser(v)
            data[sect][key] = v if os.path.isabs(v) else os.path.normpath(os.path.join(base_dir, v))
    return data


def load_raw(spec, base_dir=None, _seen=()):
    """The merged dict of a theme and the themes it extends."""
    path = find_theme(spec, base_dir)
    if path in _seen:
        raise ValueError(f"theme inheritance loop: {' -> '.join(_seen + (path,))}")
    with open(path, "rb") as f:
        data = tomllib.load(f)
    here = os.path.dirname(path)
    data = _absolutize(data, here)
    parent = data.pop("extends", None)
    if parent:
        data = _merge(load_raw(parent, here, _seen + (path,)), data)
    data.setdefault("_path", path)
    data["_path"] = path
    return data


class Theme:
    """A resolved theme. Use ``theme.color(name_or_hex)`` for colours and the namespaces
    ``grid``, ``sizes``, ``chrome``, ``template`` for the rest. ``slide_w``/``slide_h``
    are the slide size in inches."""

    def __init__(self, spec="blue", overrides=None):
        if isinstance(spec, Theme):
            raw = copy.deepcopy(spec.raw)
        elif isinstance(spec, dict):
            raw = _merge(DEFAULTS, spec)
        else:
            raw = _merge(DEFAULTS, load_raw(spec))
        if overrides:
            raw = _merge(raw, overrides)
        self.raw = raw
        self.name = raw["name"]
        self.path = raw.get("_path")
        self.colors = {k: self._hex(v, k) for k, v in raw["colors"].items()}
        fonts = dict(raw["fonts"])
        plat = fonts.pop(_settings.platform(), {}) or {}
        for p in PLATFORMS:
            fonts.pop(p, None)
        fonts.update(plat)
        self.font = fonts["regular"]
        self.font_bold = fonts.get("bold") or ""
        self.font_title = fonts.get("title") or self.font_bold or self.font
        self.font_files = list(fonts.get("files") or [])
        self.grid = SimpleNamespace(**raw["grid"])
        self.sizes = SimpleNamespace(**raw["sizes"])
        self.chrome = SimpleNamespace(**raw["chrome"])
        self.template = SimpleNamespace(**raw["template"])
        self.labels_override = dict(raw.get("labels") or {})
        self.slide_w = float(raw["slide"]["width"])
        self.slide_h = float(raw["slide"]["height"])
        self.lang = "en"
        self.labels = {}

    # ---- colours ---------------------------------------------------------------------
    @staticmethod
    def _hex(v, name="colour"):
        h = str(v).lstrip("#")
        if not re.fullmatch(r"[0-9A-Fa-f]{6}", h):
            raise ValueError(f"{name}: {v!r} is not a 6-digit hex colour")
        return h.upper()

    def color(self, c):
        """A palette name ('accent', 'muted', ...) or a hex value -> 'RRGGBB'. None stays None."""
        if c is None:
            return None
        if c in self.colors:
            return self.colors[c]
        h = str(c).lstrip("#")
        if re.fullmatch(r"[0-9A-Fa-f]{6}", h):
            return h.upper()
        raise ValueError(f"unknown colour {c!r}: use a hex value or one of {', '.join(self.colors)}")

    # ---- fonts -----------------------------------------------------------------------
    def face(self, font=None, bold=False):
        """(typeface, synthetic_bold) for a run. `font` may be None/'regular', 'title',
        'bold' or a literal family name. A configured bold face replaces synthetic bold."""
        if font in (None, "regular"):
            face = self.font
        elif font == "title":
            face = self.font_title
        elif font == "bold":
            face, bold = (self.font_bold, False) if self.font_bold else (self.font, True)
        else:
            face = font
        if bold and face == self.font and self.font_bold:
            return self.font_bold, False
        return face, bold

    def missing_fonts(self):
        """Font families of this theme that do not seem to be installed here."""
        fams = dict.fromkeys(f for f in (self.font, self.font_bold, self.font_title) if f)
        return [f for f in fams if not _settings.font_installed(f)]

    # ---- geometry --------------------------------------------------------------------
    @property
    def content_w(self):
        return self.slide_w - 2 * self.grid.margin_x
