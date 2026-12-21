# Python API

Most presentations are deck files (docs/deck-file.md). The Python API is what blocks are
made of. Use it to:

- **write your own blocks** in a deck's `blocks.py` (see [Writing blocks](#writing-blocks));
- **generate decks from data** (a `deck.py` script; `create-presentation build` runs it too,
  see `examples/python-api`);
- drop down to python-pptx through `s.raw` / `deck.prs`.

```python
from create_presentation import Deck, R, M, cols, rows, grid, inset, block, slide_type, render
from create_presentation.mathml import mr, frac, sub, sup, nary, abs_, hat, sqrt, delim
from create_presentation.latex import parse as latex      # LaTeX -> equation
from create_presentation import load, build_file          # deck files from Python
```

Units are **inches** for positions and **points** for font sizes. A *box* is a tuple
`(x, y, w, h)`. Colours are palette names of the theme (`"accent"`, `"warm"`, `"body"`,
`"muted"`, `"light"`, `"box"`, `"box_warm"`, `"box_gray"`, `"panel"`, …; see
docs/themes.md) or hex values (`"1A1A19"`, `"#1A1A19"`).

## Deck

```python
Deck(theme="blue", lang="en", logo=None, template=None, wpm=None, labels=None,
     colors=None, base_dir=None, require_sources=True)
```

| Argument | Meaning |
|---|---|
| `theme` | built-in name, path to a `.toml`, or a `Theme` |
| `lang` | `"en"`, `"ru"` (labels, run language, speaking rate); other codes fall back to English words |
| `logo`, `template` | override the theme's logo image / template `.pptx` (relative to the deck script) |
| `wpm` | words per minute for the time estimate in `speech.md` (default: 115 en, 100 ru) |
| `labels` | override words such as `{"source": "Data"}` (keys in `i18n.py`) |
| `colors` | override palette entries: `{"accent": "0B6E4F"}` |
| `base_dir` | folder for relative paths (default: the folder of the calling script) |
| `require_sources` | warn about content slides without `source=` |

### Slides

| Method | Slide |
|---|---|
| `deck.title(title, subtitle=None, meta=(), speech="", notes=())` | title slide; `meta` = lines at the bottom (authors, papers, venue) |
| `deck.content(title, source=None, speech="", notes=(), layout=None, page=True)` → `Slide` | content slide with title, logo, source line, page indicator |
| `deck.section(title, number=None, subtitle=None, speech="")` | section divider |
| `deck.references(refs, title=None)` | references; not counted in pages; also appended to `speech.md` |
| `deck.closing(text=None, subtitle=None, speech="")` | one big centred line ("Thank you!" by default) |
| `deck.blank(layout=None, title="", speech="")` → `Slide` | empty slide, optionally on a template layout |
| `deck.clone(n, text={}, delete=[], images={}, title="", speech="")` → `Slide` | copy designed sample slide *n* of the template (docs/templates.md) |

- `title` may contain `\n` for a second line. Long titles shrink automatically; pass `size=` to force a size.
- `source` is a string or a list of strings. The language's "Source:"/"Sources:" prefix is added unless the text already starts with it.
- `speech` is the spoken text. It goes into the slide notes and `speech.md`.
- `notes` is a list of exact citations (section, figure, quote). They go into the slide notes under "Sources:".
- Page numbers count every slide except references; the indicator is drawn on content slides.

### Output

| Method | |
|---|---|
| `deck.build(out_dir=".", name="presentation", render=None, backend=None, png=True)` | writes `NAME.pptx`, `speech.md`, then `NAME.pdf` and `build/render/slide-NN.png`; returns `{"pptx", "speech", "pdf", "png"}` |
| `deck.save(path)` | the `.pptx` only |
| `deck.write_speech(path)`, `deck.speech_markdown()`, `deck.word_count()` | the speech file |
| `deck.warnings()` | missing sources/speech, fonts not installed |

`build()` honours the command-line flags `--no-render` and `--backend NAME`, which
`create-presentation build` passes through. Create all slides before you call `save()`
or `build()`.

## Text

Any text argument accepts the following forms (`text.py`):

```python
"Plain, **bold**, *italic*, ==accent== and !!warm!!"        # markup string
"Line one\n- bullet\n  - sub-bullet\n## Subhead"           # one paragraph per line
[R("plain "), R("bold", bold=True, color="warm")]           # runs = one paragraph
[[R("first")], [R("second", color="muted")]]                # list of paragraphs
["first paragraph", "second **paragraph**"]                 # list of markup strings
[R("where "), M(sub("y", "i")), R(" is the answer")]        # inline equation among runs
```

`R(text, bold=, italic=, underline=, color=, size=, font=)`; `font` is `"regular"`,
`"title"`, `"bold"` or a family name. `plain(content)` strips the markup.

## Slide

`s.body` is the content band, between the title and the takeaway line. `s.full` reaches
down to the source line, for slides without a takeaway. `s.raw` is the python-pptx slide.

### Boxes

| | |
|---|---|
| `s.cols(n=2, gap=None, widths=None, box=None)` | boxes side by side (default box: `s.body`; `widths` are relative) |
| `s.rows(n=2, gap=None, heights=None, box=None)` | boxes stacked |
| `s.grid(ncols, nrows, gap=None, box=None)` | a grid, row by row |
| `inset(box, l, t=None, r=None, b=None)`, `at(box, dx, dy, w, h)`, `center(box)` | from `create_presentation.geometry` |

### Text elements

| Method | |
|---|---|
| `s.text(box, content, size=None, color="body", align="left", anchor=None, ls=None, font=None, bold=False, italic=False, space=6)` | any text; `align` left/center/right/justify, `anchor` top/middle/bottom, `ls` line spacing |
| `s.bullets(box, items, size=None, color="body", space=10)` | bulleted list |
| `s.numbered(box, items, size=19)` | list with round number badges, rows spread over the box |
| `s.takeaway(content, size=None)` | the closing line on the theme's takeaway line |
| `s.caption(box, content, size=None, color="light", align="center")` | small caption |

### Plates and diagrams

| Method | |
|---|---|
| `s.card(box, title=None, body=None, tone="accent", tsize=16, bsize=13, align="left", anchor="top")` | rounded plate with a title and body; tones `accent`, `warm`, `gray`, `panel`, `plain`, `solid` |
| `s.panel(box, tone="gray")` | background plate |
| `s.steps(box, items, tone="accent", gap=0.6)` → boxes | cards joined by arrows; items `"Title"` or `("Title", "subtitle")` |
| `s.stats(box, items, value_size=38, label_size=15, direction="rows")` | big numbers; items `(value, label[, colour])`; `direction="cols"` side by side |
| `s.bubble(box, who, says, user=True, tag=None)` | chat message (grey user / warm assistant) |
| `s.mixer(box, channels, caption=None)` | mixing-desk sliders; channels `dict(label=, value=0..1, color=, ghost=)` |
| `s.badge(cx, cy, n, d=0.52)` | number in a circle |

### Shapes and pictures

| Method | |
|---|---|
| `s.rect(box, fill="box", line=None, rounded=False, dash=False)` | rectangle (`fill=None` = no fill) |
| `s.oval(cx, cy, d, fill="accent", line=None)` | circle |
| `s.line(x1, y1, x2, y2, color="muted", width=1.25, arrow=False, dash=False)` | line |
| `s.arrow(x1, y1, x2, y2, color="accent", label=None)` | arrow with an optional label |
| `s.image(box, path, caption=None, fit="contain", align="center")` → box | picture (`fit="cover"` crops to fill); path relative to the deck |
| `s.placeholder(box, note)` | dashed frame for a picture to come |

### Tables

```python
s.table(box, rows, widths=None, size=14, row_h=0.4, style="zebra", header=True, align=None)
```

`rows` is a list of lists. A cell is a markup string, a list of runs (inline equations are
allowed), or `(text, colour)` for a highlighted cell. `style="zebra"` gives a filled
header with banded rows; `style="lines"` gives a bold header and thin rules. `widths` are
relative weights, and `align` is a list with one alignment per column.

### Equations

```python
mae = mr("MAE", plain=True) + mr(" = ") + frac("1", "n") * nary("∑", "i=1", "n",
      abs_(sub("y", "i") + mr("−") + sub(hat("y"), "i")))
s.equation(box, mae, size=24, align="left")      # a list of expressions = several lines
```

Builders: `mr(text, plain=False)`, `sup`, `sub`, `subsup`, `frac`, `delim(x, "(", ")")`,
`abs_`, `sqrt(x, degree=None)`, `nary(op, lower, upper, body)`, `hat`, `bar`, `tilde`,
`dot`, `vec`, and `raw(omml, latex, text)` for hand-written OMML. Strings become math runs.
`+` and `*` concatenate.

Each expression carries OMML, LaTeX and plain text. PowerPoint shows the editable
equation. With matplotlib installed (`pip install -e ".[math]"`), other viewers such as
LibreOffice and its PDF export show a rendered picture. Without matplotlib they show the
plain text. Inline equations (`M(...)`) always fall back to plain text outside PowerPoint.

## Writing blocks

A block is a function `fn(s, box, ...)` that draws into `box` on slide `s`. Register it
with `@block`. In deck.yaml, the value of the block's key goes to the `main` parameter and
the other keys go to the parameters with the same names. The docstring is shown by
`create-presentation blocks`.

```python
from create_presentation import block, slide_type, render

@block("timeline", main="events")
def timeline(s, box, events, color="accent", size=14):
    """A horizontal time line. events: [year, label] pairs."""
    x, y, w, h = box
    mid = y + h / 2
    s.line(x, mid, x + w, mid, color="rule", width=2)
    step = w / len(events)
    for i, (year, label) in enumerate(events):
        cx = x + step * (i + 0.5)
        s.oval(cx, mid, 0.22, color)
        s.text((cx - step / 2, mid - 0.7, step, 0.4), f"**{year}**", size=size, align="center")
        s.text((cx - step / 2, mid + 0.25, step, 0.8), label, size=size - 2, align="center")
```

```yaml
- timeline: [[2019, GPT-2], [2020, GPT-3], [2022, ChatGPT]]
  color: warm
```

- Blocks may contain other blocks: call `render(s, spec, box, where)` with a deck-file
  spec (a dict or a list). This is how `rows`, `cols` and `panel` work.
- Read colours with `s.th.color("accent")`, sizes with `s.th.sizes.body`, and the grid
  with `s.th.grid`.
- Raise `DeckError("…")` for bad input. The loader adds the location to the message.
- A slide type is `fn(deck, where, ...)` registered with `@slide_type`. It creates slides
  with `deck.content(...)`, `deck.blank(...)` and similar calls, then renders the body
  into them.
- Registering an existing name replaces the built-in block **for the deck that loads the
  file**; other decks are not affected.

## Deck files from Python

```python
from create_presentation import load, build_file
build_file("talks/my-talk/deck.yaml", render=False, overrides={"theme": "night"})
deck = load("talks/my-talk/deck.yaml")      # a Deck with all slides, not saved yet
```

### Anything else

`s.raw` is a python-pptx `Slide`, and `deck.prs` is the `Presentation`. Use them for
charts, hyperlinks or anything the helpers do not cover. Use `deck.theme.color("accent")`
to stay on the palette.
