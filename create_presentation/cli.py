"""Command line: ``create-presentation <command>`` (or ``python -m create_presentation``).

    setup    detect LibreOffice / Poppler / PowerShell once and save them to the config
    doctor   show the resolved settings, tools, fonts and themes, and what is missing
    new      scaffold a deck folder (deck.yaml + blocks.py + assets/)
    build    build a deck (deck.yaml, or a deck.py script), with --no-render / --backend
    check    validate a deck file without writing anything
    list     the presentations in the workspace folder
    blocks   list every slide type and block with its parameters
    render   render an existing .pptx to PDF + PNG previews
    inspect  list the layouts, sample slides and shape names of a .pptx template
    theme    new | from-template | preview | list: create, convert and check themes
    themes   list the available themes (same as `theme list`)
"""
import argparse
import os
import runpy
import sys

from . import settings as S
from .theme import Theme, builtin_themes, theme_dirs


def _toml_value(v):
    if isinstance(v, list):
        return "[" + ", ".join(_toml_value(x) for x in v) + "]"
    if isinstance(v, (int, float)):
        return str(v)
    return '"' + str(v).replace("\\", "\\\\").replace('"', '\\"') + '"'


def cmd_setup(a):
    path = os.path.abspath(S.FILE_NAME) if a.project else S.user_config_path()
    cfg = S.Settings()
    values = {}
    if os.path.isfile(path):
        values.update(S._read(path))
    for key, fn in (("soffice", cfg.soffice), ("pdftoppm", cfg.pdftoppm), ("powershell", cfg.powershell)):
        found = getattr(a, key) or fn()
        if found:
            values[key] = os.path.abspath(found) if os.path.exists(found) else found
    if a.backend:
        values["backend"] = a.backend
    if a.font_dir:
        values["font_dirs"] = sorted(set(values.get("font_dirs", [])) | {os.path.abspath(d) for d in a.font_dir})
    if a.workspace:
        values["workspace"] = os.path.abspath(os.path.expanduser(a.workspace))
        os.makedirs(values["workspace"], exist_ok=True)
    if a.theme_dir:
        values["theme_dirs"] = sorted(set(values.get("theme_dirs", [])) | {os.path.abspath(d) for d in a.theme_dir})
    lines = ["# create-presentation settings for this machine (written by `create-presentation setup`).",
             "# Keys: soffice, pdftoppm, powershell, backend, dpi, font_dirs, theme_dirs, workspace.", ""]
    lines += [f"{k} = {_toml_value(v)}" for k, v in values.items()]
    os.makedirs(os.path.dirname(path), exist_ok=True)
    with open(path, "w", encoding="utf-8") as f:
        f.write("\n".join(lines) + "\n")
    print(f"wrote {path}:")
    print("\n".join("  " + ln for ln in lines[3:]) or "  (nothing detected)")
    missing = [k for k in ("soffice", "pdftoppm") if k not in values]
    if missing:
        print(f"not found: {', '.join(missing)} - install them or pass --{missing[0]} PATH")


def cmd_doctor(a):
    cfg = S.Settings()
    ok = True
    print(f"platform:     {S.platform()}")
    print(f"config files: {', '.join(cfg.files) or '(none; run `create-presentation setup`)'}")
    for key, fn, need in (("soffice", cfg.soffice, "PDF/PNG with the libreoffice backend"),
                          ("pdftoppm", cfg.pdftoppm, "PNG previews (or pip install pypdfium2)"),
                          ("powershell", cfg.powershell, "powerpoint backend on Windows")):
        try:
            v = fn()
        except FileNotFoundError as e:
            v, ok = None, False
            print(f"{key + ':':13} ERROR {e}")
            continue
        print(f"{key + ':':13} {v or 'not found'}" + (f"  [{cfg.source.get(key)}]" if v else f"  (needed for {need})"))
    try:
        from .render import choose_backend
        print(f"backend:      {choose_backend(None, cfg)}  [setting: {cfg.get('backend')}]")
    except Exception as e:
        ok = False
        print(f"backend:      none - {e}")
    print(f"workspace:    {cfg.workspace() or '(not set; `create-presentation setup --workspace DIR`)'}")
    print(f"font dirs:    {', '.join(cfg.font_dirs())}")
    print(f"theme dirs:   {', '.join(theme_dirs())}")
    for name in builtin_themes():
        th = Theme(name)
        found, missing = S.find_font_files(th.font_files, cfg)
        absent = th.missing_fonts()
        state = "fonts ok" if not (missing or absent) else "; ".join(
            ([f"not installed: {', '.join(absent)}"] if absent else []) +
            ([f"missing font files: {', '.join(missing)}"] if missing else []))
        print(f"  theme {name:12} font {th.font!r}, {state}")
    try:
        import pptx, PIL  # noqa: F401
        print(f"python:       {sys.version.split()[0]}, python-pptx {pptx.__version__}, Pillow {PIL.__version__}")
    except ImportError as e:
        ok = False
        print(f"python:       missing package: {e.name} (pip install -r requirements.txt)")
    sys.exit(0 if ok else 1)


DECK_YAML = {
    "en": """# {title_l}: the source of this presentation. Edit it, then rebuild:
#   create-presentation build {dir}             (add --no-render for a fast pptx-only build)
# Format: docs/deck-file.md · all blocks and parameters: create-presentation blocks
theme: {theme}
lang: en
# logo: assets/logo.png
vars:
  src: "Author et al. (2025), “Paper title”"

slides:
  - title: Presentation title
    subtitle: One line about the talk
    meta: ["${{src}}"]
    speech: >
      Good afternoon. Today I will talk about ...

  - content: First idea
    source: "${{src}}, §2"
    body:
      cols:
        - text: |
            A paragraph with **bold** and ==accent== words
            - a bullet
            - another bullet
        - card: A card
          body: Short explanation
    takeaway: The one thing to ==remember==
    speech: >
      Let us start with ...

  - references:
      - "Author, A., & Author, B. (2025). *Paper title.* Venue. https://example.org"
""",
    "ru": """# {title_l}: исходник презентации. Правьте его и пересобирайте:
#   create-presentation build {dir}             (--no-render — быстро, только pptx)
# Формат: docs/deck-file.md · все блоки и параметры: create-presentation blocks
theme: {theme}
lang: ru
# logo: assets/logo.png
vars:
  src: "Автор и др. (2025), «Название статьи»"

slides:
  - title: Название доклада
    subtitle: Одна строка о докладе
    meta: ["${{src}}"]
    speech: >
      Добрый день. Сегодня я расскажу о ...

  - content: Первая мысль
    source: "${{src}}, §2"
    body:
      cols:
        - text: |
            Абзац с **жирным** и ==акцентом==
            - пункт списка
            - ещё пункт
        - card: Карточка
          body: Короткое пояснение
    takeaway: Главное, что нужно ==запомнить==
    speech: >
      Начнём с ...

  - references:
      - "Автор А. А. (2025). *Название статьи.* Журнал. https://example.org"
""",
}

BLOCKS_PY = '''"""Custom blocks and slide types for this deck (loaded automatically by deck.yaml).

Use them in deck.yaml like the built-in ones, e.g.  - badge_row: [A, B, C]
Defining a built-in name (card, stats, ...) replaces it for this deck only.
Reference: create-presentation blocks · docs/deck-file.md · docs/api.md
"""
from create_presentation import block, slide_type, render  # noqa: F401


@block("badge_row", main="labels")
def badge_row(s, box, labels, color="accent"):
    """Round badges in a row, one per label."""
    x, y, w, h = box
    step = w / len(labels)
    for i, label in enumerate(labels):
        s.badge(x + step * (i + 0.5), y + h / 2, label, fill=color)
'''


DECK_TEMPLATE = '''"""{title}

Build:  python deck.py            (or: create-presentation build .)
Options: --no-render (pptx + speech.md only), --backend libreoffice|powerpoint
"""
from create_presentation import Deck, R

SRC = "{src}"

deck = Deck(theme="{theme}", lang="{lang}")   # logo="assets/logo.png", template="assets/brand.pptx"

deck.title("{title}", subtitle="{subtitle}", meta=[SRC],
           speech="""{speech_title}""")

s = deck.content("{slide}", source=SRC,
                 speech="""{speech_slide}""")
left, right = s.cols(2)
s.text(left, "{text}")
s.card(right, "{card}", "{card_body}")
s.takeaway("{takeaway}")

deck.references(["{ref}"])
deck.build("out")
'''

DECK_TEXT = {
    "en": dict(title="Presentation title", subtitle="One line about the talk", src="Author et al. (2025), Paper title",
               speech_title="Good afternoon. Today I will talk about ...", slide="First idea",
               speech_slide="Let us start with ...", text="A paragraph with **bold** and ==accent== words\\n- a bullet",
               card="A card", card_body="Short explanation", takeaway="The one thing to remember",
               ref="Author, A. (2025). *Paper title.* Venue."),
    "ru": dict(title="Название доклада", subtitle="Одна строка о докладе", src="Автор и др. (2025), Название статьи",
               speech_title="Добрый день. Сегодня я расскажу о ...", slide="Первая мысль",
               speech_slide="Начнём с ...", text="Абзац с **жирным** и ==акцентом==\\n- пункт списка",
               card="Карточка", card_body="Короткое пояснение", takeaway="Главное, что нужно запомнить",
               ref="Автор А. А. (2025). *Название статьи.* Журнал."),
}


def _fail(e):
    print(f"error: {e}", file=sys.stderr)
    sys.exit(2)


def cmd_new(a):
    d = S.Settings().resolve_deck(a.dir, must_exist=False)
    target = os.path.join(d, "deck.py" if a.python else "deck.yaml")
    if os.path.exists(target) and not a.force:
        sys.exit(f"{target} exists (use --force to overwrite)")
    Theme(a.theme)   # fail early on an unknown theme
    os.makedirs(os.path.join(d, "assets"), exist_ok=True)
    if a.python:
        words = DECK_TEXT.get(a.lang, DECK_TEXT["en"])
        text = DECK_TEMPLATE.format(theme=a.theme, lang=a.lang, **words)
    else:
        tpl = DECK_YAML.get(a.lang, DECK_YAML["en"])
        text = tpl.format(theme=a.theme, dir=a.dir, title_l=os.path.basename(d))
        bp = os.path.join(d, "blocks.py")
        if not os.path.exists(bp):
            with open(bp, "w", encoding="utf-8") as f:
                f.write(BLOCKS_PY)
    with open(target, "w", encoding="utf-8") as f:
        f.write(text)
    print(f"created {target}\nnext: edit it, then `create-presentation build {a.dir}`")


def cmd_build(a):
    from .blocks import DeckError
    from .source import build_file, find_deck_file
    path = S.Settings().resolve_deck(a.deck)
    deck_file = find_deck_file(path)
    if deck_file:
        try:
            build_file(deck_file, render=False if a.no_render else None, backend=a.backend,
                       overrides={"theme": a.theme} if a.theme else None)
        except DeckError as e:
            _fail(e)
        return
    script = os.path.join(path, "deck.py") if os.path.isdir(path) else path
    if not os.path.isfile(script):
        _fail(f"no deck.yaml or deck.py in {path}")
    argv = [script] + (["--no-render"] if a.no_render else []) + (["--backend", a.backend] if a.backend else [])
    sys.argv = argv
    sys.path.insert(0, os.path.dirname(script))
    runpy.run_path(script, run_name="__main__")


def cmd_check(a):
    from .blocks import DeckError
    from .source import find_deck_file, load, registry_scope
    f = find_deck_file(S.Settings().resolve_deck(a.deck))
    if not f:
        _fail(f"no deck.yaml in {a.deck}")
    try:
        with registry_scope():
            deck = load(f)
    except DeckError as e:
        _fail(e)
    words = deck.word_count()
    print(f"ok: {f}: {len(deck.slides)} slides, {words} words (~{words / deck.wpm:.1f} min)")
    for w in deck.warnings():
        print(f"warning: {w}")


def cmd_blocks(a):
    from .source import _load_modules, describe, find_deck_file, read, registry_scope
    with registry_scope():
        if a.deck:
            f = find_deck_file(S.Settings().resolve_deck(a.deck))
            if f:
                _load_modules(read(f), os.path.dirname(f), f)
        print("\n".join(describe(markdown=a.markdown)))


def cmd_list(a):
    import time
    import yaml
    root = os.path.abspath(a.dir) if a.dir else S.Settings().workspace()
    if not root:
        _fail("no workspace: pass a folder, or run `create-presentation setup --workspace DIR` once")
    rows = []
    for name in sorted(os.listdir(root)):
        d = os.path.join(root, name)
        f = next((os.path.join(d, n) for n in ("deck.yaml", "deck.yml", "deck.py")
                  if os.path.isfile(os.path.join(d, n))), None)
        if not f:
            continue
        title, slides, theme = "", "?", ""
        if f.endswith((".yaml", ".yml")):
            try:
                with open(f, encoding="utf-8") as fh:
                    data = yaml.safe_load(fh) or {}
                sl = data.get("slides") or []
                slides = len(sl)
                first = sl[0] if sl else {}
                title = str(next(iter(first.values()), "")) if isinstance(first, dict) else str(first)
                theme = str(data.get("theme", "blue"))
            except Exception as e:
                title = f"(cannot read: {e.__class__.__name__})"
        out = os.path.join(d, "out")
        pdfs = [os.path.join(out, p) for p in os.listdir(out)] if os.path.isdir(out) else []
        pdfs = [p for p in pdfs if p.endswith(".pdf")]
        built = time.strftime("%Y-%m-%d %H:%M", time.localtime(max(map(os.path.getmtime, pdfs)))) if pdfs else "never"
        rows.append((name, str(slides), theme, built, title.replace("\n", " ")[:60]))
    if not rows:
        print(f"no presentations in {root} (create one: create-presentation new NAME)")
        return
    print(f"{root}")
    w = [max(len(r[i]) for r in rows + [("name", "slides", "theme", "built", "title")]) for i in range(4)]
    for r in [("name", "slides", "theme", "built", "title")] + rows:
        print("  " + "  ".join(r[i].ljust(w[i]) for i in range(4)) + "  " + r[4])


def cmd_render(a):
    from .render import render
    fonts = list(a.font or [])
    if a.theme:
        fonts += Theme(a.theme).font_files
    render(a.pptx, a.out, backend=a.backend, png=not a.no_png, font_files=fonts, dpi=a.dpi)


def cmd_inspect(a):
    from .template import describe
    print("\n".join(describe(a.pptx, a.text_len)))


def cmd_themes(a):
    for name in builtin_themes():
        th = Theme(name)
        print(f"{name:12} {th.raw.get('description', '')}  [{th.path}]")


def cmd_theme_new(a):
    from .themegen import new_theme
    path = new_theme(a.name, base=a.base, out=a.out, extends=a.extends, description=a.description or "",
                     force=a.force)
    print(f"wrote {path}\nnext: edit it, then `create-presentation theme preview {path}`")


def cmd_theme_from_template(a):
    from .themegen import from_template
    path, notes = from_template(a.pptx, name=a.name, out=a.out, layout=a.layout,
                                use_template=not a.no_template, copy=not a.link, force=a.force)
    print(f"wrote {path}")
    for n in notes:
        print(f"  - {n}")
    print(f"next: check the colours and fonts, then `create-presentation theme preview {path}`")


def cmd_theme_preview(a):
    from .specimen import build_specimen
    name = os.path.splitext(os.path.basename(a.theme))[0]
    out = a.out or os.path.join(os.getcwd(), f"preview-{name}")
    from .blocks import DeckError
    try:
        build_specimen(a.theme, out, lang=a.lang, render=not a.no_render, logo=a.logo)
    except (DeckError, FileNotFoundError) as e:
        _fail(e)


def main(argv=None):
    p = argparse.ArgumentParser(prog="create-presentation", description=__doc__,
                                formatter_class=argparse.RawDescriptionHelpFormatter)
    sub = p.add_subparsers(dest="cmd", required=True)

    q = sub.add_parser("setup", help="detect tools once and save them to the config file")
    q.add_argument("--project", action="store_true", help="write ./create-presentation.toml instead of the user config")
    q.add_argument("--soffice"); q.add_argument("--pdftoppm"); q.add_argument("--powershell")
    q.add_argument("--backend", choices=["auto", "libreoffice", "powerpoint", "none"])
    q.add_argument("--font-dir", action="append", help="extra folder with font files (repeatable)")
    q.add_argument("--theme-dir", action="append", help="extra folder with theme .toml files (repeatable)")
    q.add_argument("--workspace", help="folder for your presentations, one sub-folder each")
    q.set_defaults(fn=cmd_setup)

    q = sub.add_parser("doctor", help="show settings, tools, fonts and themes")
    q.set_defaults(fn=cmd_doctor)

    q = sub.add_parser("new", help="scaffold a deck folder (deck.yaml + blocks.py + assets/)")
    q.add_argument("dir"); q.add_argument("--theme", default="blue"); q.add_argument("--lang", default="en")
    q.add_argument("--python", action="store_true", help="a deck.py script instead of deck.yaml")
    q.add_argument("--force", action="store_true")
    q.set_defaults(fn=cmd_new)

    q = sub.add_parser("build", help="build a deck (folder with deck.yaml or deck.py, or the file)")
    q.add_argument("deck")
    q.add_argument("--no-render", action="store_true"); q.add_argument("--backend")
    q.add_argument("--theme", help="build with another theme (deck.yaml only)")
    q.set_defaults(fn=cmd_build)

    q = sub.add_parser("list", help="the presentations in the workspace (or in DIR)")
    q.add_argument("dir", nargs="?")
    q.set_defaults(fn=cmd_list)

    q = sub.add_parser("check", help="validate a deck.yaml without writing files")
    q.add_argument("deck")
    q.set_defaults(fn=cmd_check)

    q = sub.add_parser("blocks", help="list slide types and blocks with parameters")
    q.add_argument("deck", nargs="?", help="also list the custom blocks of this deck folder")
    q.add_argument("--markdown", action="store_true")
    q.set_defaults(fn=cmd_blocks)

    q = sub.add_parser("render", help="render a .pptx to PDF and PNG previews")
    q.add_argument("pptx"); q.add_argument("--out", help="output folder (default: next to the pptx)")
    q.add_argument("--backend"); q.add_argument("--no-png", action="store_true"); q.add_argument("--dpi", type=int)
    q.add_argument("--theme", help="hand this theme's font files to LibreOffice")
    q.add_argument("--font", action="append", help="font file name or path for LibreOffice (repeatable)")
    q.set_defaults(fn=cmd_render)

    q = sub.add_parser("inspect", help="list layouts, sample slides and shape names of a .pptx")
    q.add_argument("pptx"); q.add_argument("--text-len", type=int, default=60)
    q.set_defaults(fn=cmd_inspect)

    q = sub.add_parser("themes", help="list available themes")
    q.set_defaults(fn=cmd_themes)

    t = sub.add_parser("theme", help="create, convert and preview themes").add_subparsers(dest="sub", required=True)
    q = t.add_parser("list", help="list available themes")
    q.set_defaults(fn=cmd_themes)
    q = t.add_parser("new", help="new theme: a full copy of a base theme, or a short file that extends it")
    q.add_argument("name"); q.add_argument("--from", dest="base", default="blue", help="base theme (default: blue)")
    q.add_argument("--extends", action="store_true", help="write `extends = BASE` plus commented keys instead of a full copy")
    q.add_argument("--out", help="file or folder (default: first theme_dirs folder, else the current folder)")
    q.add_argument("--description"); q.add_argument("--force", action="store_true")
    q.set_defaults(fn=cmd_theme_new)
    q = t.add_parser("from-template", help="derive a theme from a .pptx template (colours, fonts, grid, logo)")
    q.add_argument("pptx"); q.add_argument("--name"); q.add_argument("--out")
    q.add_argument("--layout", help="layout for content slides (default: Title Only / Title and Content / ...)")
    q.add_argument("--no-template", action="store_true",
                   help="only take colours/fonts/grid; do not build decks on top of the template file")
    q.add_argument("--link", action="store_true",
                   help="reference the .pptx where it is instead of copying it next to the theme")
    q.add_argument("--force", action="store_true")
    q.set_defaults(fn=cmd_theme_from_template)
    q = t.add_parser("preview", help="build the specimen deck (every element) in a theme")
    q.add_argument("theme", help="theme name or .toml path"); q.add_argument("--out")
    q.add_argument("--lang", default="en"); q.add_argument("--logo"); q.add_argument("--no-render", action="store_true")
    q.set_defaults(fn=cmd_theme_preview)

    a = p.parse_args(argv)
    a.fn(a)


if __name__ == "__main__":
    main()
