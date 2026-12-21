# Setup, settings and rendering

## Settings

Machine-specific values are configured once and then used by every command and deck.
There are no paths in function calls and none in the code.

Lookup order (the first one found wins):

1. environment variables `CREATE_PRESENTATION_*`;
2. `create-presentation.toml` in the current folder or any parent folder (project settings;
   git-ignored by default);
3. the user config: `~/.config/create-presentation/config.toml` on macOS and Linux
   (`$XDG_CONFIG_HOME` if set), `%APPDATA%\create-presentation\config.toml` on Windows;
4. auto-detection: `PATH`, then the usual install locations.

| Key | Environment variable | Meaning |
|---|---|---|
| `soffice` | `CREATE_PRESENTATION_SOFFICE` | LibreOffice executable |
| `pdftoppm` | `CREATE_PRESENTATION_PDFTOPPM` | Poppler `pdftoppm` |
| `powershell` | `CREATE_PRESENTATION_POWERSHELL` | PowerShell (Windows backend) |
| `backend` | `CREATE_PRESENTATION_BACKEND` | `auto` · `libreoffice` · `powerpoint` · `none` |
| `dpi` | `CREATE_PRESENTATION_DPI` | PNG preview resolution (default 110) |
| `font_dirs` | `CREATE_PRESENTATION_FONT_DIRS` | extra font folders (`os.pathsep`-separated in the variable) |
| `theme_dirs` | `CREATE_PRESENTATION_THEME_DIRS` | extra theme folders |
| `workspace` | `CREATE_PRESENTATION_WORKSPACE` | the folder that holds your presentations, one sub-folder each |

Relative paths in a config file are relative to that file.

```sh
create-presentation setup                          # detect tools -> user config
create-presentation setup --theme-dir ~/themes     # also register a theme folder
create-presentation setup --workspace ~/Presentations   # where `new NAME` creates presentations
create-presentation setup --project                # write ./create-presentation.toml instead
create-presentation doctor                         # what was found, and from where
```

Example `config.toml`:

```toml
soffice = "/Applications/LibreOffice.app/Contents/MacOS/soffice"
pdftoppm = "/opt/homebrew/bin/pdftoppm"
backend = "auto"
theme_dirs = ["~/Documents/themes"]
workspace = "~/Presentations"
```

## Workspace

Each presentation lives in its own folder, separate from the library:

```
~/Presentations/                 <- workspace
  ml-metrics/   deck.yaml  blocks.py  assets/  out/
  persona-talk/ deck.yaml  assets/  out/
  themes/       optional: your themes, register with `setup --theme-dir`
```

With a workspace configured, the CLI takes bare names: `create-presentation new
ml-metrics`, `build ml-metrics`, `check ml-metrics`, and `list` shows every
presentation with its slide count, theme and last build. Paths still work everywhere, so a
presentation can also live inside another project (for example `english-lessons/articles/5/presentation`).
Keeping the workspace in its own git repository is a good idea; `out/` can be
git-ignored.

## Rendering backends

| Backend | Platforms | How | Notes |
|---|---|---|---|
| `libreoffice` | macOS, Windows, Linux | headless LibreOffice with a throw-away profile, then `pdftoppm` (or `pypdfium2`) for PNGs | the theme's `files` fonts are copied into the profile, because headless LibreOffice on macOS does not see some system fonts |
| `powerpoint` | Windows | PowerPoint through COM (`render_powerpoint.ps1`) | exact rendering; close the file in PowerPoint first |
| `auto` | all | PowerPoint on Windows if installed, else LibreOffice | default |
| `none` | all | no rendering | same as `--no-render` |

Outputs: `OUT/NAME.pdf` and `OUT/build/render/slide-01.png, slide-02.png, …`. Old PNGs are
deleted first, so a shorter deck leaves no stale previews behind.

Render any `.pptx`: `create-presentation render deck.pptx --theme blue` (`--theme` hands
that theme's font files to LibreOffice).

## Troubleshooting

| Symptom | Fix |
|---|---|
| `no renderer found` | install LibreOffice, then `create-presentation setup` |
| a font looks wrong in the PNGs | `doctor` lists missing fonts; install them or change `[fonts]` |
| equations show as plain text in the PDF | `pip install -e ".[math]"` (matplotlib); inline `M(...)` is always text outside PowerPoint |
| no PNGs on Windows with LibreOffice | `pip install pypdfium2`, or install Poppler and run `setup` |
| PowerPoint export fails | close the file in PowerPoint; check `doctor` finds PowerShell |
| `soffice is set to … but that file does not exist` | the config points at an old path: rerun `setup` or fix the TOML |
