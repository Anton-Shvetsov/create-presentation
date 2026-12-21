# Themes

A theme is a TOML file with every visual decision of a deck. The same `deck.py` builds in
another style if you change only `Deck(theme=...)`.

## Where themes are found

- by name (`Deck(theme="blue")`): in the folders of the `theme_dirs` setting first, then in
  the built-in `create_presentation/themes/`;
- by path (`Deck(theme="themes/brand/brand.toml")`): relative to the deck script.

`create-presentation theme list` shows what is available. To make your own themes
available by name everywhere, run `create-presentation setup --theme-dir path/to/themes`
once.

## Making a theme

```sh
create-presentation theme new mine --from blue              # full editable copy of blue
create-presentation theme new mine --from blue --extends    # short file: extends = "blue" + commented keys
create-presentation theme from-template brand.pptx --out themes/brand   # from a designer's template
create-presentation theme preview mine                      # specimen deck; look at the PNGs
```

`--out` takes a folder or a `.toml` path. Without it, the theme is written to the first
`theme_dirs` folder, or to the current folder if none is configured.

### From a template

`theme from-template` reads the `.pptx` and writes a theme next to a copy of it (use
`--link` to reference the original instead):

- **colours** come from what the sample slides actually use (text and fills, weighted).
  The template's colour scheme is only a fallback, because brand templates often keep the
  Office defaults there. Accent and warm colours are darkened until they reach a contrast
  of 3:1 on the background. Tints for boxes and panels are mixed from them;
- **fonts** are the most used typefaces of large text (titles) and small text (body);
- **grid and title size** come from the title and body placeholders of the content layout
  (`Title Only`, `Title and Content`, or their Russian names, or `--layout NAME`);
- **logo**: pictures on the master or layout are drawn by the template itself. Otherwise a
  small picture repeated in a corner of the sample slides is exported as the logo;
- `[template]` points at the template, so its masters, layouts and sample slides are used
  (`--no-template` keeps only colours, fonts and grid).

The command prints what it decided and which fonts are not installed. Always check the
TOML and the preview: the result is a good start, not a final design.

## Keys

All keys with defaults are in `create_presentation/theme.py` (`DEFAULTS`). Keys you leave
out keep their defaults, or the values of the theme named in `extends`.

```toml
name = "mine"
description = "One line shown by `theme list`"
extends = "blue"            # optional: inherit everything, override below

[slide]                     # inches; ignored when [template] file is set (the template decides)
width = 13.333
height = 7.5

[fonts]                     # family names as the office app knows them
regular = "Arial"
bold = ""                   # a separate bold face ("Avenir Next Demi Bold"); empty = synthetic bold
title = ""                  # titles; empty = bold face, else regular
files = []                  # font FILE NAMES handed to LibreOffice when rendering (looked up in font folders)

[fonts.macos]               # per-platform overrides of any [fonts] key (also .windows, .linux)
regular = "Avenir Next"
bold = "Avenir Next Demi Bold"
files = ["Avenir Next.ttc"]

[colors]                    # 6-digit hex
background = "FFFFFF"       # slide background (not applied on template decks)
title = "006CDC"            # slide titles
accent = "006CDC"           # ==accent== spans, bullets, arrows, badges, accent cards
warm = "D9480F"             # !!warm!! spans: problems, unwanted things
body = "1A1A19"             # text
muted = "6A6A6A"            # secondary text
light = "9A9A9A"            # captions, source line
rule = "D6D6D6"             # thin lines
box = "E8F1FC"              # accent card fill
box_warm = "FDEBE3"         # warm card / assistant bubble fill
box_gray = "F1F1F1"         # gray card / user bubble fill
panel = "F7F8FA"            # mixer panel
panel_line = "E3E6EB"
rail = "DCDCDC"             # slider rails, page-indicator rail
page_inactive = "B7B7B7"    # other page numbers
on_accent = "FFFFFF"        # text on accent fills (badges, table header)
table_header = "006CDC"
table_row = "E8F1FC"
table_row_alt = "FFFFFF"

[grid]                      # inches
margin_x = 0.60             # left/right margin
title_y = 0.38              # top of the slide title
title_h = 1.15
body_top = 1.75             # top of s.body
body_bottom = 5.70          # bottom of s.body
takeaway_y = 5.95           # the closing line
source_y = 6.82             # the source line
gap = 0.30                  # default gap of cols/rows/grid

[sizes]                     # points
title = 30
title_slide = 44
subtitle = 22
meta = 13
section = 40
body = 16
takeaway = 19
source = 10
caption = 11
references = 15

[chrome]
logo = ""                   # image, relative to this file; drawn top right on every slide
logo_height = 0.62
logo_title_height = 0.80
page = "blocks"             # blocks (three slots + thumb) | number | none
title_bar = true            # accent bar left of the title on the title slide
source_prefix = true        # add "Source:" / "Источник:"

[template]
file = ""                   # .pptx whose masters, layouts and sample slides are used
content_layout = ""         # layout name for content slides; "" = the emptiest layout
title_placeholder = false   # write titles into the layout's title placeholder instead of drawing them
source_placeholder = -1     # placeholder idx for the source line; -1 = draw it
keep_samples = false        # keep the template's own sample slides in the output

[labels]                    # override language words, e.g. source = "Data"
```

## Fonts across machines

Font *names* are what the `.pptx` stores. If a font is missing, the viewer substitutes
another one and line breaks change. Hence:

- use per-platform tables (`[fonts.macos]`, `[fonts.windows]`, `[fonts.linux]`) for system
  fonts. The deck is built with the fonts of the machine that builds it;
- for brand fonts, install them on every machine that builds or presents the deck.
  `doctor` and `build` warn when a theme font is not installed;
- `files` lists font file names that headless LibreOffice should load (needed on macOS for
  system fonts such as Avenir Next). They are looked up in the system and user font folders
  and in the `font_dirs` setting, never by absolute path.
