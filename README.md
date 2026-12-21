# create-presentation

Each presentation is its own folder, and its content is an editable file, `deck.yaml`,
assembled from **blocks** such as text,
cards, steps, stats, tables, equations, pictures and sliders. One command turns it into an
editable PowerPoint file with speaker notes, a speech script, and a PDF with PNG previews.
Themes, brand templates, block defaults and the blocks themselves can all be replaced.

```yaml
# talks/my-talk/deck.yaml
theme: blue
lang: en
vars:
  src: "Doe & Roe (2025), “A study of examples”"

slides:
  - title: How examples teach
    subtitle: A short talk
    speech: Good afternoon …

  - content: Three steps
    source: "${src}, §3"
    body:
      - steps: [[Collect, many examples], [Pick, the clearest], [Test, on new readers]]
      - stats: [["72 %", learned faster], ["×2", fewer questions, warm]]
        direction: cols
    takeaway: A few ==clear examples== beat a long manual
    speech: The method has three steps …

  - references:
      - "Doe, J., & Roe, R. (2025). *A study of examples.* Journal of Samples."
```

```sh
create-presentation build talks/my-talk
# -> talks/my-talk/out/presentation.pptx  (editable, speech in the notes)
#    talks/my-talk/out/speech.md          (script with word count and timing)
#    talks/my-talk/out/presentation.pdf   (for presenting)
#    talks/my-talk/out/build/render/slide-NN.png  (previews to check the layout)
```

## Install (once per machine)

The project runs in its **own** virtual environment (`.venv`), never in the system Python.

| | |
|---|---|
| macOS / Linux | `./bootstrap.sh` (add `--link` to put `create-presentation` on `PATH` via `~/.local/bin`) |
| Windows | `powershell -ExecutionPolicy Bypass -File bootstrap.ps1` (add `-AddToPath`) |
| conda instead | `conda env create -f environment.yml && conda activate presentation && pip install -e ".[math]"` |

Bootstrap creates `.venv` with Python 3.11 or newer and installs the package in editable
mode (dependencies in `pyproject.toml`; `requirements.txt` mirrors them). It then runs
`create-presentation setup`, which finds LibreOffice, Poppler and PowerShell and saves
their locations to the user config, so no command or deck needs paths. Finally it runs
`create-presentation doctor`. If you install a tool later, rerun `setup`. Details are in
[docs/setup.md](docs/setup.md).

External tools:

| Tool | Needed for | macOS | Windows | Linux |
|---|---|---|---|---|
| LibreOffice | PDF + PNG (`libreoffice` backend) | `brew install --cask libreoffice` | installer from libreoffice.org | `apt install libreoffice-impress` |
| Poppler (`pdftoppm`) | PNG previews | `brew install poppler` | or `pip install pypdfium2` | `apt install poppler-utils` |
| Microsoft PowerPoint | exact rendering (`powerpoint` backend) | – | used automatically if installed | – |

Without `--link` or `-AddToPath`, call `<repo>/.venv/bin/create-presentation` (on Windows,
`<repo>\.venv\Scripts\create-presentation.exe`).

## Commands

| Command | What it does |
|---|---|
| `new NAME\|DIR [--theme T] [--lang L]` | create a presentation folder: `deck.yaml`, `blocks.py`, `assets/` |
| `build NAME\|DIR [--no-render] [--backend B] [--theme T]` | build it (`deck.yaml`, or a `deck.py` script) |
| `check NAME\|DIR` | validate a deck file; nothing is written |
| `list [DIR]` | the presentations in the workspace: slides, theme, last build |
| `blocks [DIR] [--markdown]` | every slide type and block with its parameters (including DIR's own blocks) |
| `render X.pptx [--out D] [--theme T]` | PDF + PNG for any .pptx |
| `inspect X.pptx` | layouts, sample slides and shape names of a template |
| `theme list` | available themes |
| `theme new NAME [--from T] [--extends]` | new theme: a full copy of T, or a short file that extends it |
| `theme from-template X.pptx [--name N] [--out D]` | derive a theme from a designer's template (colours, fonts, grid, logo) |
| `theme preview THEME [--out D]` | the specimen deck (every block) in a theme |
| `setup [--workspace D] [--font-dir D] [--theme-dir D]` / `doctor` | configure this machine / show what was found |

`NAME` is a presentation folder inside the **workspace** (set once with
`create-presentation setup --workspace ~/Presentations`), and `DIR` is any path. Each
presentation keeps its own `deck.yaml`, `blocks.py`, `assets/` and `out/`.

## What can be customised

| Level | How |
|---|---|
| look of all decks | a theme (`theme new`, `theme from-template`, docs/themes.md) |
| look of one deck | `style:` / `colors:` in deck.yaml override any theme key |
| block parameters | `defaults:` in deck.yaml, or `[blocks.<type>]` in a theme |
| blocks and slide types | `blocks.py` next to deck.yaml: `@block` / `@slide_type`, new ones or replacements of built-ins |
| everything | the Python API (`Deck`, `Slide`) |

## Documentation

| | |
|---|---|
| [AGENTS.md](AGENTS.md) | rules and workflow for coding agents: read first |
| [docs/deck-file.md](docs/deck-file.md) | the deck.yaml format: slides, blocks, layout, text markup, customisation |
| [docs/blocks.md](docs/blocks.md) | every slide type and block with parameters (generated) |
| [docs/themes.md](docs/themes.md) | theme keys, creating themes, converting templates |
| [docs/templates.md](docs/templates.md) | building on a designer's .pptx: layouts, cloning designed slides |
| [docs/api.md](docs/api.md) | Python API: `Deck`, `Slide`, writing blocks |
| [docs/setup.md](docs/setup.md) | settings, config files, environment variables, rendering backends, troubleshooting |
| [docs/workflow.md](docs/workflow.md) | making a good talk: storyline, sources, speech, review loop |
| [examples/](examples) | `quickstart`, `article-talk` (a real 9-slide talk), `lecture-ru` (Russian, equations, custom block, dark theme), `brand-template`, `python-api` |

## Repository layout

```
create_presentation/
  source.py      deck files: loading, slide types, variables, custom blocks, errors
  blocks.py      block registry, layout containers (rows, cols, grid, stack, panel), built-in blocks
  deck.py        Deck: slide factory, chrome (title, logo, source, page indicator), notes, speech, build
  slide.py       Slide: drawing primitives and elements used by the blocks
  text.py        runs, inline markup, paragraphs
  latex.py       LaTeX subset -> native equations
  mathml.py      equation builders (OMML + picture fallback + text)
  geometry.py    boxes: cols, rows, grid, inset
  theme.py       themes (TOML, extends, per-platform fonts)
  themegen.py    theme new / from-template
  template.py    designer templates: layouts, cloning, inspect
  render.py      LibreOffice / PowerPoint backends, PNG previews
  settings.py    machine settings (tools, font and theme folders)
  i18n.py        language words (en, ru)
  specimen.yaml  every block on one deck (theme preview)
  themes/        built-in themes: blue, night
examples/  tests/  docs/  skills/
```

Tests: `.venv/bin/python -m unittest discover -s tests` (they do not render).
