"""Blocks: the building units of a slide.

A slide body in deck.yaml is a tree of blocks. Containers (``rows``, ``cols``, ``grid``,
``stack``, ``panel``) split their box among their children; leaf blocks (``text``,
``card``, ``stats``, ``image``, ``table``, ``equation``, ...) draw into their box.

A block is written as a mapping whose *first key that names a block* is its type. The
value of that key is the block's main argument (or all its parameters, if it is a
mapping); the remaining keys are parameters::

    - card: Worked                 # type "card", main argument title="Worked"
      body: "- short examples"     # parameter
      tone: warm
    - stats:                       # main argument items=[...]
        - ["12 %", "of the time", warm]
      weight: 2                    # layout key: share of the parent's space

Layout keys understood by every block: ``weight`` (relative share in rows/cols),
``width``/``height`` (fixed inches in cols/rows), ``pad`` (inset: one number or
[left, top, right, bottom]), ``at`` ([x, y, w, h] in slide inches, ignores the parent).

Register your own blocks (or replace built-in ones) in a ``blocks.py`` next to deck.yaml::

    from create_presentation import block

    @block("timeline", main="events")
    def timeline(s, box, events, color="accent"):
        "A horizontal time line. events: [year, label] pairs."
        ...draw with s.text / s.line / s.rect ...

Defaults for any block parameter can be set per deck (``defaults:`` in deck.yaml) or per
theme (``[blocks.card]`` table).
"""
import difflib
import inspect

from . import geometry

LAYOUT_KEYS = ("weight", "width", "height", "pad", "at")


class DeckError(ValueError):
    """A mistake in a deck file, with the place where it was found."""


class Block:
    def __init__(self, name, fn, main):
        self.name, self.fn, self.main = name, fn, main
        sig = inspect.signature(fn)
        self.params = [p for p in list(sig.parameters.values())[2:] if not p.name.startswith("_")]
        self.accepts_any = any(p.kind == p.VAR_KEYWORD for p in self.params)
        self.doc = inspect.getdoc(fn) or ""

    def signature(self):
        out = []
        for p in self.params:
            if p.kind == p.VAR_KEYWORD:
                out.append("**" + p.name)
            elif p.default is p.empty:
                out.append(p.name)
            else:
                out.append(f"{p.name}={p.default!r}")
        return ", ".join(out)


BLOCKS = {}


def block(name=None, main=None):
    """Decorator: register fn(s, box, ...) as a block. `main` names the parameter that
    receives the value of the type key when that value is not a mapping (default: the
    first parameter after `box`). Registering an existing name replaces it."""
    def deco(fn):
        n = name or fn.__name__
        params = list(inspect.signature(fn).parameters)[2:]
        BLOCKS[n] = Block(n, fn, main or (params[0] if params else None))
        return fn
    return deco


def suggest(word, choices):
    m = difflib.get_close_matches(word, list(choices), n=1)
    return f" (did you mean {m[0]!r}?)" if m else ""


def parse(spec, where, registry=None, default_type="text"):
    """(type, params, layout) of a block spec. Strings are text blocks, lists are rows."""
    registry = BLOCKS if registry is None else registry
    if isinstance(spec, str):
        if spec in registry and registry[spec].main is None:      # e.g. "spacer"
            return spec, {}, {}
        return default_type, {registry[default_type].main: spec}, {}
    if isinstance(spec, list):
        return "rows", {"items": spec}, {}
    if not isinstance(spec, dict):
        raise DeckError(f"{where}: expected a block (mapping), got {type(spec).__name__}: {spec!r}")
    kind = next((k for k in spec if k in registry), None)
    if kind is None:
        keys = [k for k in spec if k not in LAYOUT_KEYS]
        hint = suggest(keys[0], registry) if keys else ""
        raise DeckError(f"{where}: no known type among keys {keys}{hint}; "
                        f"types: {', '.join(sorted(registry))}")
    b = registry[kind]
    val = spec[kind]
    params, layout = {}, {}
    if isinstance(val, dict):
        for k, v in val.items():
            (layout if k in LAYOUT_KEYS else params)[k] = v
    elif b.main is not None:
        params[b.main] = val
    for k, v in spec.items():
        if k == kind:
            continue
        (layout if k in LAYOUT_KEYS else params)[k] = v
    if not b.accepts_any:
        known = {p.name for p in b.params}
        for k in params:
            if k not in known:
                raise DeckError(f"{where}: {kind!r} has no parameter {k!r}{suggest(k, known)}; "
                                f"parameters: {b.signature()}")
    return kind, params, layout


def render(s, spec, box, where="body"):
    """Draw block `spec` (and its children) into `box` on slide `s`."""
    kind, params, layout = parse(spec, where)
    box = _apply_layout(box, layout, where)
    defaults = dict(s.deck.block_defaults.get(kind, {}))
    defaults.update(params)
    try:
        BLOCKS[kind].fn(s, box, **_with_where(kind, defaults, where))
    except DeckError:
        raise
    except TypeError as e:
        raise DeckError(f"{where}: {kind}: {e}; parameters: {BLOCKS[kind].signature()}") from e


def _with_where(kind, params, where):
    if kind in CONTAINERS:
        params = dict(params, _where=where)
    return params


def _apply_layout(box, layout, where):
    if "at" in layout:
        at = layout["at"]
        if not (isinstance(at, (list, tuple)) and len(at) == 4):
            raise DeckError(f"{where}: `at` must be [x, y, w, h] in inches")
        box = tuple(float(v) for v in at)
    if "pad" in layout:
        p = layout["pad"]
        box = geometry.inset(box, *(p if isinstance(p, (list, tuple)) else [p]))
    return box


def _split(total, children, gap, fixed_key, sizes=None):
    """Lengths of children along one axis: fixed (inches) first, the rest by weight."""
    specs = []
    for i, ch in enumerate(children):
        if sizes is not None and i < len(sizes):
            specs.append(("rel", float(sizes[i])))
            continue
        lay = _layout_of(ch)
        if fixed_key in lay:
            specs.append(("abs", float(lay[fixed_key])))
        else:
            specs.append(("rel", float(lay.get("weight", 1))))
    free = total - gap * (len(children) - 1) - sum(v for k, v in specs if k == "abs")
    rel = sum(v for k, v in specs if k == "rel") or 1
    return [v if k == "abs" else free * v / rel for k, v in specs]


def _layout_of(spec):
    """Layout keys of a child spec, at its top level or inside its type's mapping."""
    if not isinstance(spec, dict):
        return {}
    lay = {k: v for k, v in spec.items() if k in LAYOUT_KEYS}
    for v in spec.values():
        if isinstance(v, dict):
            lay.update({k: x for k, x in v.items() if k in LAYOUT_KEYS})
    return lay


CONTAINERS = {"rows", "cols", "grid", "stack", "panel"}


# --- containers -------------------------------------------------------------------------
@block("rows", main="items")
def rows(s, box, items, gap=None, heights=None, _where="rows"):
    """Children stacked top to bottom. Each child takes `height` inches or a share by
    `weight` (default 1); `heights` sets relative shares for all children at once."""
    gap = s.th.grid.gap if gap is None else gap
    x, y, w, h = box
    for i, (ch, ln) in enumerate(zip(items, _split(h, items, gap, "height", heights))):
        render(s, ch, (x, y, w, ln), f"{_where} › item {i + 1}")
        y += ln + gap


@block("cols", main="items")
def cols(s, box, items, gap=None, widths=None, _where="cols"):
    """Children side by side. Each child takes `width` inches or a share by `weight`;
    `widths` sets relative shares for all children at once."""
    gap = s.th.grid.gap if gap is None else gap
    x, y, w, h = box
    for i, (ch, ln) in enumerate(zip(items, _split(w, items, gap, "width", widths))):
        render(s, ch, (x, y, ln, h), f"{_where} › item {i + 1}")
        x += ln + gap


@block("grid", main="items")
def grid(s, box, items, columns=2, gap=None, _where="grid"):
    """Children in a grid of `columns`, filled row by row."""
    gap = s.th.grid.gap if gap is None else gap
    nrows = -(-len(items) // columns)
    for i, (ch, b) in enumerate(zip(items, geometry.grid(box, columns, nrows, gap))):
        render(s, ch, b, f"{_where} › item {i + 1}")


@block("stack", main="items")
def stack(s, box, items, _where="stack"):
    """Children drawn on top of each other in the same box (e.g. a panel, then text)."""
    for i, ch in enumerate(items):
        render(s, ch, box, f"{_where} › item {i + 1}")


@block("panel", main="tone")
def panel(s, box, tone="gray", items=None, padding=0.25, gap=None, radius=0.08, _where="panel"):
    """A rounded plate (tone: gray, accent, warm, panel); optional `items` are laid out
    as rows inside it, `padding` inches in (one number, [x, y] or [left, top, right, bottom])."""
    s.panel(box, tone, radius=radius)
    if items:
        pad = padding if isinstance(padding, (list, tuple)) else [padding]
        rows(s, geometry.inset(box, *pad), items if isinstance(items, list) else [items], gap=gap,
             _where=f"{_where} › items")


@block("spacer", main=None)
def spacer(s, box):
    """Empty space (use `weight`, `width` or `height` to size it)."""


# --- text ------------------------------------------------------------------------------
@block("text", main="content")
def text(s, box, content, size=None, color="body", align="left", anchor=None, ls=None, font=None,
         bold=False, italic=False, space=6):
    """Text with markup: **bold**, *italic*, ==accent==, !!warm!!, $LaTeX$; '- ' bullets,
    '## ' subheads; one paragraph per line. anchor: top | middle | bottom."""
    s.text(box, content, size=size, color=color, align=align, anchor=anchor, ls=ls, font=font,
           bold=bold, italic=italic, space=space)


@block("bullets", main="items")
def bullets(s, box, items, size=None, color="body", space=10, anchor=None):
    """A bulleted list; items are markup strings."""
    s.bullets(box, items, size=size, color=color, space=space, anchor=anchor)


@block("numbered", main="items")
def numbered(s, box, items, size=19, color="accent"):
    """A list with round number badges, spread over the box."""
    s.numbered(box, items, size=size, color=color)


@block("caption", main="content")
def caption(s, box, content, size=None, color="light", align="center", anchor=None):
    """Small text, e.g. under a picture or an illustration."""
    s.caption(box, content, size=size, color=color, align=align, anchor=anchor)


@block("quote", main="text")
def quote(s, box, text, by=None, size=21, color="body", by_color="muted", anchor="top"):
    """A quotation in italics with an optional smaller attribution line."""
    from .text import R, markup
    paras = [markup(text, italic=True)]
    if by:
        paras.append([R("— " + by, size=round(size * 0.65), color=by_color)])
    s.text(box, paras, size=size, color=color, anchor=anchor, ls=1.08, space=8)


# --- plates and diagrams ------------------------------------------------------------------
@block("card", main="title")
def card(s, box, title=None, body=None, tone="accent", tsize=16, bsize=13, align="left", anchor="top",
         fill=None, color=None):
    """A rounded plate with a bold title and optional body (markup). tone: accent, warm,
    gray, panel, plain, solid."""
    s.card(box, title, body, tone=tone, tsize=tsize, bsize=bsize, align=align, anchor=anchor,
           fill=fill, color=color)


@block("stats", main="items")
def stats(s, box, items, value_size=38, label_size=15, value_w=None, direction="rows", color="accent"):
    """Big numbers: items are [value, label] or [value, label, colour].
    direction: rows (stacked) | cols (side by side)."""
    s.stats(box, items, value_size=value_size, label_size=label_size, value_w=value_w,
            direction=direction, color=color)


@block("steps", main="items")
def steps(s, box, items, tone="accent", gap=0.6, tsize=16, bsize=12, arrow_color="accent"):
    """Cards joined by arrows; items are 'Title' or [Title, subtitle]."""
    s.steps(box, items, tone=tone, gap=gap, tsize=tsize, bsize=bsize, arrow_color=arrow_color)


@block("bubble", main="says")
def bubble(s, box, says, who="User", user=True, size=14, tag=None):
    """A chat message: user=true grey, user=false warm (the assistant)."""
    s.bubble(box, who, says, user=user, size=size, tag=tag)


@block("mixer", main="channels")
def mixer(s, box, channels, label_size=12, panel=True, caption=None):
    """Mixing-desk sliders. channels: {label, value 0..1, color?, ghost? (earlier value)}."""
    s.mixer(box, channels, label_size=label_size, panel=panel, caption=caption)


@block("arrow", main="direction")
def arrow(s, box, direction="right", color="accent", label=None, width=1.75):
    """An arrow across its box: right, left, down or up (put it between other blocks)."""
    x, y, w, h = box
    cx, cy = x + w / 2, y + h / 2
    ends = {"right": (x, cy, x + w, cy), "left": (x + w, cy, x, cy),
            "down": (cx, y, cx, y + h), "up": (cx, y + h, cx, y)}
    s.arrow(*ends[direction], color=color, width=width, label=label)


@block("line", main="points")
def line(s, box, points, color="muted", width=1.25, arrow=False, dash=False):
    """A straight line between two points [x1, y1, x2, y2] in slide inches (ignores the
    box); arrow=true puts a head at the second point."""
    s.line(*[float(v) for v in points], color=color, width=width, arrow=arrow, dash=dash)


@block("rule", main="color")
def rule(s, box, color="rule", width=1.0, dash=False):
    """A horizontal line through the middle of its box."""
    x, y, w, h = box
    s.line(x, y + h / 2, x + w, y + h / 2, color=color, width=width, dash=dash)


# --- pictures, tables, equations ------------------------------------------------------------
@block("image", main="path")
def image(s, box, path, caption=None, fit="contain", align="center"):
    """A picture (path relative to the deck file). fit: contain | cover."""
    s.image(box, path, caption=caption, fit=fit, align=align)


@block("placeholder", main="note")
def placeholder(s, box, note):
    """A dashed frame for a picture that is still to come."""
    s.placeholder(box, note)


@block("table", main="rows")
def table(s, box, rows, widths=None, size=14, row_h=0.4, style="zebra", header=True, align=None):
    """A table: rows are lists of cells; a cell is markup or {text, color} to highlight.
    style: zebra | lines. widths: relative column weights."""
    s.table(box, rows, widths=widths, size=size, row_h=row_h, style=style, header=header, align=align)


@block("equation", main="latex")
def equation(s, box, latex, size=22, align="left", color="body"):
    """A native, editable equation from LaTeX (a list = several lines). Supported: \\frac,
    \\sqrt, _ ^, \\sum \\prod \\int with limits, \\hat \\bar \\tilde \\vec, \\left( \\right),
    |x|, \\mathrm, \\text, Greek letters and common symbols."""
    from .latex import parse as parse_latex
    exprs = [parse_latex(x) for x in (latex if isinstance(latex, list) else [latex])]
    s.equation(box, exprs if len(exprs) > 1 else exprs[0], size=size, align=align, color=color)
