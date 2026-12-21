# Instructions for coding agents

This repository is a library of presentation **blocks** plus a CLI. A presentation is an
editable `deck.yaml` file in the talk's own folder; you edit that file and rebuild it.
Two kinds of task are common: **writing or editing a deck**, and **changing the library**.

## Environment

- Use the project's own interpreter and CLI, never the system Python:
  `<repo>/.venv/bin/create-presentation` and `<repo>/.venv/bin/python` (on Windows,
  `.venv\Scripts\…`). If `.venv` is missing, run `./bootstrap.sh` (`bootstrap.ps1` on
  Windows).
- When rendering fails or looks wrong, run `create-presentation doctor`. It shows the
  tools, config files, fonts and themes that were found.
- Never pass or hardcode tool paths or absolute paths. Tools come from the settings
  (`create-presentation setup`, docs/setup.md). Paths in a deck are relative to
  `deck.yaml`.

## Writing or editing a deck

1. **Agree on the storyline first.** Before writing the deck, present an outline: one line
   per slide with the title, the takeaway and what is shown. Ask about audience, length,
   language and theme. See docs/workflow.md.
2. One presentation is one folder. `create-presentation list` shows the presentations in
   the workspace. For a new deck, run `create-presentation new NAME --lang en --theme blue`
   (it goes into the workspace) or give a path. Then edit `deck.yaml` in that folder. Never
   put two presentations in one folder, and never edit the generated `.pptx`.
3. Format: docs/deck-file.md. Blocks and parameters: `create-presentation blocks` (or
   docs/blocks.md). A working example of every block: `create_presentation/specimen.yaml`;
   a real talk: `examples/article-talk/deck.yaml`.
4. Each content slide gets a `source` (the footer), `speech` (the spoken text), usually a
   `takeaway`, and `notes` with exact citations (section, figure, quote). Full references
   go on a `references` slide. Put repeated source strings in `vars`.
5. Lay out the body with containers (`cols`, `rows`, `grid`, `panel`, `stack`) and
   `weight`/`width`/`height`. Use `at: [x, y, w, h]` only for genuinely free diagrams. Use
   palette names for colours (`accent`, `warm`, `muted`), not hex values.
6. If something needs custom drawing, write a block in the deck's `blocks.py`
   (`@block("name", main="...")`, with a docstring). Do not cram it into deck.yaml with
   dozens of `at`/`line` blocks.
7. Validate quickly with `create-presentation check path/to/talk`. Errors name the slide
   and the block path and suggest fixes. Then build with
   `create-presentation build path/to/talk`.
8. **Look at the PNGs** (`out/build/render/slide-NN.png`). Check for overflowing or clipped
   text, overlaps, empty areas, contrast, missing glyphs and alignment. Fix the file and
   rebuild. Text size is not measured automatically, so the render is the only check.
9. Report what you checked, the warnings (missing sources or speech, missing fonts) and
   what needs the user's decision.

YAML pitfalls: put text in quotes when it contains `: `, ` #`, a `?` inside `{…}`, or
starts with `*`, `!`, `&`, `[`, `{`. Write LaTeX in single quotes.

## Themes and templates

- `create-presentation theme list` lists the themes. Built in are `blue` (light) and
  `night` (dark).
- `theme new NAME --from blue [--extends]`, then edit the TOML (docs/themes.md).
- From a designer's .pptx: `theme from-template brand.pptx --out themes/brand`. Read the
  printed notes, check the TOML, run `theme preview themes/brand/brand.toml` and look at
  the PNGs.
- Designed template slides: `- clone: N` with `text: {shape name: …}`. Get the names from
  `create-presentation inspect brand.pptx` (docs/templates.md).
- For one deck only, use `style:` / `colors:` / `defaults:` in deck.yaml instead of a new
  theme.

## Changing the library

- Every module's docstring states its responsibility; the README lists them.
- Visual parameters belong in themes. A new one needs a key in `theme.py: DEFAULTS`, the
  built-in theme files and docs/themes.md.
- A new built-in block: a `Slide` method that draws into a box (slide.py), plus a
  registered block in blocks.py with a docstring. Add it to `specimen.yaml` and
  regenerate docs/blocks.md:
  `.venv/bin/create-presentation blocks --markdown > docs/blocks.md` (keep the header lines).
- Keep it cross-platform: paths via `os.path`/`pathlib`, tools via `settings.py`.
- Tests: `.venv/bin/python -m unittest discover -s tests`. After visual changes, run
  `create-presentation theme preview blue --out /tmp/preview`, build `examples/*`, and look
  at the PNGs.
- Documentation, docstrings and comments are in English.
- Commits: on `main`, one-line messages, no `Co-Authored-By` trailer.
