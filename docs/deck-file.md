# The deck file (deck.yaml)

Every presentation has its own folder, usually inside the workspace (docs/setup.md). The
presentation itself is one editable file in that folder, `deck.yaml`, next to its assets.
You (or an agent) edit the file and rebuild it as often as needed:

```sh
create-presentation build talks/my-talk            # pptx + speech.md + pdf + png previews
create-presentation build talks/my-talk --no-render
create-presentation check talks/my-talk            # validate only, nothing is written
```

```
talks/my-talk/
  deck.yaml        the presentation: settings + slides made of blocks
  blocks.py        optional: your own blocks / slide types (loaded automatically)
  assets/          pictures, logo, template
  out/             build output (presentation.pptx, speech.md, presentation.pdf, build/render/)
```

`create-presentation new talks/my-talk --lang en --theme blue` creates this skeleton.
`create-presentation blocks` lists every slide type and block with its parameters (the
same list is in [blocks.md](blocks.md)). [create_presentation/specimen.yaml](../create_presentation/specimen.yaml)
uses every block.

## Top level

```yaml
theme: blue                     # name, or a path to a .toml relative to this file
lang: en                        # en | ru | ... : labels, run language, speaking rate
logo: assets/logo.png           # optional; overrides the theme's logo
template: assets/brand.pptx     # optional; build on a designer's template
style:                          # optional; override any theme table for this deck
  colors: {accent: "0B6E4F"}
  sizes: {title: 28}
  chrome: {page: number}
colors: {warm: "C2410C"}        # shortcut for style.colors
defaults:                       # optional; default parameters per block type
  card: {tsize: 18}
  numbered: {size: 17}
labels: {source: Data}          # optional; override language words
wpm: 120                        # optional; speaking rate for the time estimate
vars:                           # values reused as ${name} anywhere below
  src: "Doe & Roe (2025), “A study of examples”"
blocks: [diagrams.py]           # optional; extra Python files with blocks (blocks.py is automatic)
output: {dir: out, name: presentation}
require_sources: true           # warn about content slides without `source`
slides: [...]
```

Unknown keys are errors, and the message suggests the closest valid key.

## Slides

Each slide is a mapping. Its **first key that names a slide type** gives the type, and the
value of that key is the type's main argument:

```yaml
slides:
  - title: How examples teach            # title slide
    subtitle: A short talk
    meta: ["${src}"]
    speech: Good afternoon …

  - section: Results                     # section divider
    number: 2

  - content: Three steps                 # content slide (the usual one)
    source: "${src}, §3"                 # footer; a list = several sources
    notes: ["§3.1: exact quote …"]       # exact citations → speaker notes
    body: …                              # blocks (below)
    takeaway: A few ==clear examples== beat a long manual
    speech: >
      The method has three steps …

  - blank:                               # free-form slide; body fills the whole content area
    body: …

  - clone: 1                             # designed sample slide of the template
    text: {Title: My talk}

  - references:
      - "Doe, J. (2025). *A study of examples.* Journal."

  - closing: Thank you!
    subtitle: Questions?
```

A plain string is a content slide with that title. Common slide keys:

| key | slides | meaning |
|---|---|---|
| `speech` | all | the spoken text, which goes into the notes and `speech.md`; use `>` for long text |
| `notes` | all | exact citations, listed under "Sources:" in the notes |
| `source` | content | the footer; the "Source:" prefix is added automatically |
| `body` | content, blank, clone | blocks |
| `takeaway` | content, blank | the closing line; without it, the body reaches down to the footer |
| `layout` | content, blank | template layout name |
| `page` | content, blank, clone | show the page indicator |
| `size` | title, content | title font size |

## Blocks

A body is a block, a list of blocks (stacked as rows), or a string (a text block). A
block is a mapping whose **first key that names a block** is its type. The value of that
key is the main argument, or all the parameters if the value is a mapping. Other keys are
parameters or layout keys:

```yaml
body:
  cols:                                  # container: children side by side
    widths: [1.2, 1]                     # relative widths (or `weight:` on each child)
    items:
      - text: |                          # text with markup, one paragraph per line
          Plain, **bold**, *italic*, ==accent==, !!warm!!, $x_i^2$
          - a bullet
          ## A subhead
      - rows:                            # container: children stacked
          - card: Worked                 # main argument = title
            body: "- short examples"
            tone: accent
          - stats:                       # main argument = items
              - ["72 %", learned faster]
              - ["×2", fewer questions, warm]
            direction: cols
            height: 1.6                  # fixed height in inches inside rows
```

These are the same two ways of writing a block:

```yaml
- card: Worked
  tone: warm
- card: {title: Worked, tone: warm}
```

### Layout

| Container | Children are placed |
|---|---|
| `rows` (or a plain list) | top to bottom |
| `cols` | left to right |
| `grid` (`columns: 3`) | in a grid, row by row |
| `stack` | on top of each other in the same box |
| `panel` (`items:`, `padding:`) | on a rounded plate, as rows |

Layout keys work on any block:

| key | meaning |
|---|---|
| `weight` | share of the parent's free space (default 1) |
| `height` / `width` | fixed size in inches inside `rows` / `cols` |
| `pad` | inset: `0.2`, `[x, y]` or `[left, top, right, bottom]`; negative values grow the box |
| `at` | `[x, y, w, h]` in slide inches; ignores the parent (free placement) |

`spacer` takes up space; `arrow: right|left|down|up` draws an arrow across its box;
`rule` is a horizontal line; `line: [x1, y1, x2, y2]` draws a line between two points
given in slide inches.

### Text

Wherever text is expected:

- a markup string: `**bold**`, `*italic*`, `==accent==`, `!!warm!!`, `$LaTeX$` inline
  equations (`\$` for a dollar sign); lines starting with `- ` are bullets (indent by two
  spaces for sub-bullets) and lines starting with `## ` are subheads;
- runs: `[{text: "Researcher: ", bold: true, color: muted}, {text: "…"}]`
  (keys: `bold`, `italic`, `underline`, `color`, `size`, `font`);
- a list of paragraphs, each a markup string or a list of runs.

Colours are palette names (`accent`, `warm`, `body`, `muted`, `light`, `box`, …) or hex values.

### Equations

```yaml
- equation: '\mathrm{MAE} = \frac{1}{n}\sum_{i=1}^{n} |y_i - \hat{y}_i|'
  size: 24
```

Use single quotes so that backslashes stay as typed. The supported LaTeX is listed in
`create_presentation/latex.py`. PowerPoint shows an editable equation, and other viewers
show a picture (needs matplotlib) or, for inline `$…$`, plain text.

### Tables

```yaml
- table:
    - [Model, Accuracy]
    - [Baseline, "71 %"]
    - [Ours, {text: "84 %", color: accent}]     # highlighted cell
  widths: [2, 1]
  style: lines                                  # or zebra (default)
```

## Reuse and customisation

- **Variables**: `vars: {src: "…"}`, then `"${src}, §2"` anywhere; `$${` gives a literal `${`.
- **YAML anchors** repeat whole blocks: `- &fail {panel: gray, …}`, then `- *fail`.
- **Theme overrides**: `style:` and `colors:` (see docs/themes.md for every key).
- **Block defaults**: `defaults: {card: {tsize: 18}}` (a theme can also set `[blocks.card]`).
- **Your own blocks**: put a `blocks.py` next to deck.yaml:

  ```python
  from create_presentation import block, slide_type, render

  @block("timeline", main="events")
  def timeline(s, box, events, color="accent"):
      """A horizontal time line. events: [year, label] pairs."""
      x, y, w, h = box
      ...                                  # draw with s.text, s.line, s.rect, s.badge (docs/api.md)

  @slide_type("quote_slide", main="text")
  def quote_slide(deck, where, text, by=None, speech=""):
      """A slide with one large quotation."""
      s = deck.blank(title="Quote", speech=speech)
      render(s, {"quote": text, "by": by, "size": 30}, s.full, where)
  ```

  Then use `- timeline: [[2019, GPT-2], [2020, GPT-3]]` and `- quote_slide: "…"`.
  Registering a built-in name (such as `card`) replaces that block **for this deck only**.
  `create-presentation blocks talks/my-talk` lists your blocks too.
- **Python only**: `Deck`/`Slide` (docs/api.md) for decks generated from data.

## Errors

Mistakes are reported with their location, and a suggestion where possible:

```
error: deck.yaml: slide 3 'The cheater turned bad' › body › item 1: 'card' has no parameter 'titel' (did you mean 'title'?); parameters: title=None, body=None, tone='accent', …
error: deck.yaml: invalid YAML: … tip: put text in quotes when it contains ': ', ' #', '?', '{', '[' …
```

Put text in quotes whenever it contains `: `, ` #`, `?` inside `{…}`, or starts with
`*`, `!`, `&`, `@`, `%`, `[` or `{`.
