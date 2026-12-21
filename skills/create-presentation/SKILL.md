---
name: create-presentation
description: Create or edit a presentation (slides, deck, talk, lecture, .pptx) as a deck.yaml built from blocks with the create-presentation library - themes, brand templates, speaker notes, speech script, PDF/PNG previews. Use when the user asks to make, change, restyle or rebuild a presentation, convert a .pptx template into a theme, or preview a theme.
---

# create-presentation

Presentations are editable `deck.yaml` files built from blocks. This skill lives in
`<repo>/skills/create-presentation/`; the repository root is two levels up. Its
`AGENTS.md` is the full rulebook, so read it once per session.

## Tools

- CLI: `<repo>/.venv/bin/create-presentation` (Windows:
  `<repo>\.venv\Scripts\create-presentation.exe`), or `create-presentation` if it is on
  `PATH`. If `.venv` does not exist, run `<repo>/bootstrap.sh` (or `bootstrap.ps1`).
- Use this CLI and the repo's `.venv` Python only, never the system Python. Do not pass
  tool paths; run `create-presentation doctor` if rendering fails.

## Workflow

1. Agree on the storyline with the user first: audience, length, language, theme, and
   one line per slide (title, takeaway, what is shown). Ask before you build.
2. One presentation is one folder. `create-presentation list` shows the existing ones (in
   the workspace). Create one with `create-presentation new <name-or-dir> --lang <en|ru>
   --theme <name>`, or edit the existing `<talk-dir>/deck.yaml`. Never edit the generated .pptx.
3. Write the slides. Format: `<repo>/docs/deck-file.md`. Blocks: `create-presentation blocks`.
   Examples: `<repo>/create_presentation/specimen.yaml` and
   `<repo>/examples/article-talk/deck.yaml`. Every content slide needs `source`, `speech`,
   usually a `takeaway`, and `notes` with exact citations. End with a `references` slide.
4. Custom drawing goes into `<talk-dir>/blocks.py` as `@block` functions (see
   `<repo>/docs/api.md`, "Writing blocks").
5. `create-presentation check <talk-dir>`, then `create-presentation build <talk-dir>`.
6. Look at every `<talk-dir>/out/build/render/slide-NN.png`. Check for overflow, overlap,
   empty space, contrast and missing fonts. Fix deck.yaml, rebuild, and look again.
7. Report the outputs (`out/presentation.pdf`, `.pptx`, `speech.md`), the warnings, and
   any open questions.

## Themes and templates

- `create-presentation theme list | new NAME --from blue | preview THEME`
- From a designer's .pptx: `create-presentation theme from-template brand.pptx --out <dir>`,
  then `create-presentation inspect brand.pptx` for the shape names used by `- clone: N`.
- Overrides for one deck: `style:`, `colors:`, `defaults:` in deck.yaml.

Install for all projects (once): link this folder into `~/.claude/skills/`, for example
`ln -s <repo>/skills/create-presentation ~/.claude/skills/create-presentation`.
