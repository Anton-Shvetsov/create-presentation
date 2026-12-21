"""Deck files: a presentation as an editable YAML document (deck.yaml).

    create-presentation build talks/my-talk          # finds talks/my-talk/deck.yaml

The file lists deck settings and slides; each slide is a slide type (title, content,
section, references, closing, blank, clone, or your own) with blocks in its body. The
format is documented in docs/deck-file.md; ``create-presentation blocks`` lists every
block and slide type with its parameters.

Customisation, from light to heavy:

* ``style:`` overrides any theme table (colours, sizes, grid, chrome, fonts);
* ``defaults:`` sets default parameters per block type;
* ``blocks.py`` next to deck.yaml (or files listed under ``blocks:``) registers new blocks
  and slide types with ``@block`` / ``@slide_type``, or replaces built-in ones, for this
  deck only;
* the Python API (Deck/Slide) for anything else.
"""
import contextlib
import copy
import difflib
import hashlib
import importlib.util
import os
import re
import sys

import yaml

from . import blocks as B
from .blocks import Block, DeckError, parse, render
from .deck import Deck

DECK_FILES = ("deck.yaml", "deck.yml")
TOP_KEYS = {
    "theme": "theme name or path to a .toml",
    "lang": "en | ru | ... (labels, run language, speaking rate)",
    "logo": "image shown on every slide (relative to this file)",
    "template": "designer .pptx to build on (relative to this file)",
    "style": "overrides of theme tables: colors, fonts, grid, sizes, chrome, template, labels",
    "colors": "shortcut for style.colors",
    "defaults": "default parameters per block type, e.g. {card: {tsize: 18}}",
    "labels": "override language words, e.g. {source: Data}",
    "wpm": "speaking rate for the time estimate",
    "vars": "values reused as ${name} anywhere in the file",
    "blocks": "python file(s) with custom blocks / slide types (blocks.py is loaded automatically)",
    "output": "{dir: out, name: presentation}",
    "require_sources": "warn about content slides without a source (default true)",
    "slides": "the list of slides",
}

SLIDE_TYPES = {}


def slide_type(name=None, main=None):
    """Decorator: register fn(deck, where, ...) as a slide type usable in deck.yaml.
    `where` is a location string for error messages; pass it to render(...)."""
    def deco(fn):
        n = name or fn.__name__
        params = list(__import__("inspect").signature(fn).parameters)[2:]
        SLIDE_TYPES[n] = Block(n, fn, main or (params[0] if params else None))
        return fn
    return deco


def _body(s, body, takeaway, where):
    if body is not None:
        render(s, body, s.body if takeaway else s.full, f"{where} › body")
    if takeaway:
        s.takeaway(takeaway)


# --- built-in slide types -----------------------------------------------------------------
@slide_type("title")
def _title(deck, where, title, subtitle=None, meta=(), speech="", notes=(), size=None):
    """The title slide: title, subtitle, meta lines (authors, papers, venue)."""
    deck.title(title, subtitle=subtitle, meta=meta or (), speech=speech or "", notes=notes or (), size=size)


@slide_type("content")
def _content(deck, where, title, source=None, speech="", notes=(), body=None, takeaway=None, layout=None,
             page=True, size=None):
    """A content slide: title, blocks in `body`, a `takeaway` line, `source` footer.
    The body fills the band above the takeaway (or down to the source line without one)."""
    s = deck.content(title, source=source, speech=speech or "", notes=notes or (), layout=layout,
                     page=page, size=size)
    _body(s, body, takeaway, where)


@slide_type("section")
def _section(deck, where, title, number=None, subtitle=None, speech="", notes=()):
    """A section divider with an optional big number."""
    deck.section(title, number=number, subtitle=subtitle, speech=speech or "", notes=notes or ())


@slide_type("references")
def _references(deck, where, refs, title=None, size=None, speech="", notes=()):
    """The references slide (markup strings: *italic* titles). Not counted in pages."""
    deck.references(refs, title=title, size=size, speech=speech or "", notes=notes or ())


@slide_type("closing")
def _closing(deck, where, text=None, subtitle=None, speech="", notes=()):
    """One big centred line ("Thank you!" in the deck language by default)."""
    deck.closing(text, subtitle=subtitle, speech=speech or "", notes=notes or ())


@slide_type("blank")
def _blank(deck, where, title="", body=None, takeaway=None, layout=None, speech="", notes=(), page=False):
    """An empty slide (optionally on a template layout) with blocks in `body` placed in
    the full content area; use `at: [x, y, w, h]` on blocks for free placement."""
    s = deck.blank(layout=layout, title=title, speech=speech or "", notes=notes or (), page=page)
    _body(s, body, takeaway, where)


@slide_type("clone")
def _clone(deck, where, sample, text=None, delete=(), images=None, title="", speech="", notes=(), page=False,
           body=None):
    """A designed sample slide of the template, with its text/pictures replaced
    (shape names from `create-presentation inspect`)."""
    try:
        s = deck.clone(int(sample), text=text, delete=delete or (), images=images, title=title,
                       speech=speech or "", notes=notes or (), page=page)
    except (KeyError, IndexError, ValueError) as e:
        raise DeckError(f"{where}: {e}") from e
    if body is not None:
        render(s, body, s.full, f"{where} › body")


# --- loading --------------------------------------------------------------------------------
_VAR = re.compile(r"\$\$\{|\$\{([A-Za-z_][\w.-]*)\}")


def _subst(obj, vars_, where):
    if isinstance(obj, str):
        def rep(m):
            if m.group(0) == "$${":
                return "${"
            k = m.group(1)
            if k not in vars_:
                raise DeckError(f"{where}: unknown variable ${{{k}}}; vars: {', '.join(vars_) or '(none)'}")
            return str(vars_[k])
        return _VAR.sub(rep, obj)
    if isinstance(obj, list):
        return [_subst(x, vars_, where) for x in obj]
    if isinstance(obj, dict):
        return {k: _subst(v, vars_, where) for k, v in obj.items()}
    return obj


def find_deck_file(path):
    """deck.yaml inside a folder, or the file itself."""
    if os.path.isdir(path):
        for n in DECK_FILES:
            p = os.path.join(path, n)
            if os.path.isfile(p):
                return os.path.abspath(p)
        return None
    return os.path.abspath(path) if path.endswith((".yaml", ".yml")) else None


def read(path, extra_vars=None):
    with open(path, encoding="utf-8") as f:
        try:
            data = yaml.safe_load(f) or {}
        except yaml.YAMLError as e:
            raise DeckError(f"{path}: invalid YAML: {e}\n  tip: put text in quotes when it contains "
                            "': ', ' #', '?', '{', '[' or starts with *, !, &, @, %") from e
    if not isinstance(data, dict):
        raise DeckError(f"{path}: the top level must be a mapping with `slides:`")
    for k in data:
        if k not in TOP_KEYS:
            m = difflib.get_close_matches(k, TOP_KEYS, n=1)
            raise DeckError(f"{path}: unknown top-level key {k!r}" + (f" (did you mean {m[0]!r}?)" if m else "")
                            + f"; keys: {', '.join(TOP_KEYS)}")
    if not isinstance(data.get("slides"), list) or not data["slides"]:
        raise DeckError(f"{path}: `slides:` must be a non-empty list")
    vars_ = dict(data.pop("vars", None) or {}, **(extra_vars or {}))
    for _ in range(5):          # variables may refer to other variables
        vars_ = {k: _subst(v, vars_, f"{path}: vars") for k, v in vars_.items()}
    return _subst(data, vars_, path)


def _load_modules(data, base_dir, path):
    files = data.get("blocks") or []
    files = [files] if isinstance(files, str) else list(files)
    auto = os.path.join(base_dir, "blocks.py")
    package_dir = os.path.dirname(os.path.abspath(__file__))     # specimen.yaml lives next to the library
    if os.path.isfile(auto) and "blocks.py" not in files and os.path.abspath(base_dir) != package_dir:
        files.insert(0, "blocks.py")
    for f in files:
        p = os.path.join(base_dir, f)
        if not os.path.isfile(p):
            raise DeckError(f"{path}: blocks file not found: {p}")
        name = "deck_blocks_" + hashlib.sha1(p.encode()).hexdigest()[:10]
        spec = importlib.util.spec_from_file_location(name, p)
        mod = importlib.util.module_from_spec(spec)
        sys.path.insert(0, base_dir)
        try:
            spec.loader.exec_module(mod)
        finally:
            sys.path.remove(base_dir)


@contextlib.contextmanager
def registry_scope():
    """Custom blocks of one deck do not leak into the next one built in the same process."""
    saved_b, saved_s = dict(B.BLOCKS), dict(SLIDE_TYPES)
    try:
        yield
    finally:
        B.BLOCKS.clear(); B.BLOCKS.update(saved_b)
        SLIDE_TYPES.clear(); SLIDE_TYPES.update(saved_s)


def load(path, overrides=None, vars=None):
    """A Deck with every slide of the deck file built (not saved yet).
    overrides: top-level keys replacing the file's (e.g. {"theme": "night"});
    vars: extra ${name} values."""
    path = os.path.abspath(path)
    base_dir = os.path.dirname(path)
    data = read(path, vars)
    data.update(overrides or {})
    _load_modules(data, base_dir, path)
    style = copy.deepcopy(data.get("style") or {})
    if data.get("labels"):
        style.setdefault("labels", {}).update(data["labels"])
    try:
        deck = Deck(theme=data.get("theme", "blue"), lang=data.get("lang", "en"), logo=data.get("logo"),
                    template=data.get("template"), wpm=data.get("wpm"), colors=data.get("colors"),
                    base_dir=base_dir, require_sources=data.get("require_sources", True), style=style,
                    defaults=data.get("defaults"))
    except (FileNotFoundError, ValueError, KeyError) as e:
        raise DeckError(f"{path}: {e}") from e
    deck.source_file = path
    for i, spec in enumerate(data["slides"], 1):
        label = ""
        if isinstance(spec, dict):
            first = next(iter(spec.values()), "")
            label = f" {str(first)[:40]!r}" if isinstance(first, (str, int)) else ""
        where = f"{os.path.basename(path)}: slide {i}{label}"
        kind, params, _ = parse(spec, where, registry=SLIDE_TYPES, default_type="content")
        try:
            SLIDE_TYPES[kind].fn(deck, where, **params)
        except DeckError:
            raise
        except FileNotFoundError as e:
            raise DeckError(f"{where}: {e}") from e
        except TypeError as e:
            raise DeckError(f"{where}: {kind}: {e}; parameters: {SLIDE_TYPES[kind].signature()}") from e
    deck.output = dict({"dir": "out", "name": "presentation"}, **(data.get("output") or {}))
    return deck


def build_file(path, render=None, backend=None, overrides=None, out_dir=None, vars=None):
    """Load a deck file and build it (pptx, speech.md, pdf, png). Returns build()'s dict."""
    with registry_scope():
        deck = load(path, overrides, vars)
        out = out_dir or deck.output["dir"]
        return deck.build(out, name=deck.output["name"], render=render, backend=backend)


def describe(markdown=False):
    """Lines documenting every slide type and block currently registered."""
    out = []
    for title, reg in (("Slide types", SLIDE_TYPES), ("Blocks", B.BLOCKS)):
        out += [f"## {title}", ""] if markdown else [title.upper()]
        for name in sorted(reg):
            b = reg[name]
            doc = " ".join(b.doc.split())
            if markdown:
                out += [f"### `{name}`", "", f"`{name}: <{b.main}>` · parameters: `{b.signature()}`", "", doc, ""]
            else:
                out += [f"  {name}  (main: {b.main})", f"      {b.signature()}", f"      {doc}"]
        out.append("")
    return out
