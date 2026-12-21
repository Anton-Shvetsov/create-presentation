"""Machine-specific settings: where the tools and fonts are on *this* computer.

Nothing in the package hardcodes a path. Every value is looked up in this order, the
first one found wins:

1. environment variables (``CREATE_PRESENTATION_*``);
2. ``create-presentation.toml`` in the current directory or any parent directory;
3. ``<user config dir>/create-presentation/config.toml``
   (``~/.config`` on macOS/Linux, ``%APPDATA%`` on Windows);
4. auto-detection (``PATH`` and the usual install locations of each platform).

Run ``create-presentation doctor`` to see what was found and where it came from.

Keys (TOML file / environment variable):

=================  ===================================  =======================================
key                environment variable                 meaning
=================  ===================================  =======================================
soffice            CREATE_PRESENTATION_SOFFICE          LibreOffice executable
pdftoppm           CREATE_PRESENTATION_PDFTOPPM         Poppler ``pdftoppm`` executable
powershell         CREATE_PRESENTATION_POWERSHELL       PowerShell executable (Windows backend)
backend            CREATE_PRESENTATION_BACKEND          auto | libreoffice | powerpoint | none
dpi                CREATE_PRESENTATION_DPI              resolution of the PNG previews
font_dirs          CREATE_PRESENTATION_FONT_DIRS        extra font folders (os.pathsep-separated)
theme_dirs         CREATE_PRESENTATION_THEME_DIRS       extra theme folders (os.pathsep-separated)
workspace          CREATE_PRESENTATION_WORKSPACE        folder holding your presentations, one
                                                        sub-folder each (``new/build NAME``)
=================  ===================================  =======================================
"""
import glob
import os
import shutil
import sys
import tomllib

PREFIX = "CREATE_PRESENTATION_"
FILE_NAME = "create-presentation.toml"
LIST_KEYS = ("font_dirs", "theme_dirs")
DEFAULTS = {"backend": "auto", "dpi": 110}


def platform():
    """'windows', 'macos' or 'linux' (anything else counts as linux)."""
    if sys.platform.startswith("win"):
        return "windows"
    if sys.platform == "darwin":
        return "macos"
    return "linux"


def user_config_path():
    if platform() == "windows":
        base = os.environ.get("APPDATA") or os.path.expanduser("~")
    else:
        base = os.environ.get("XDG_CONFIG_HOME") or os.path.expanduser("~/.config")
    return os.path.join(base, "create-presentation", "config.toml")


def project_config_path(start=None):
    d = os.path.abspath(start or os.getcwd())
    while True:
        p = os.path.join(d, FILE_NAME)
        if os.path.isfile(p):
            return p
        parent = os.path.dirname(d)
        if parent == d:
            return None
        d = parent


def _read(path):
    """A config file, with relative paths resolved against the file's own folder."""
    with open(path, "rb") as f:
        data = tomllib.load(f)
    base = os.path.dirname(os.path.abspath(path))

    def fix(p):
        p = os.path.expanduser(os.path.expandvars(p))
        return p if os.path.isabs(p) else os.path.normpath(os.path.join(base, p))

    if isinstance(data.get("workspace"), str):
        data["workspace"] = fix(data["workspace"])
    for k in ("soffice", "pdftoppm", "powershell"):
        v = data.get(k)
        if isinstance(v, str) and (os.sep in v or "/" in v):     # a path, not a bare command
            data[k] = fix(v)
    for k in LIST_KEYS:
        if k in data:
            data[k] = [fix(p) for p in data[k]]
    return data


class Settings:
    """Resolved settings. ``source[key]`` tells where each value came from."""

    def __init__(self, cwd=None):
        self.values, self.source = dict(DEFAULTS), {k: "default" for k in DEFAULTS}
        self.files = []
        for path in (user_config_path(), project_config_path(cwd)):
            if path and os.path.isfile(path):
                self.files.append(path)
                for k, v in _read(path).items():
                    if k in LIST_KEYS:     # lists from several files add up
                        self.values[k] = self.values.get(k, []) + list(v)
                    else:
                        self.values[k] = v
                    self.source[k] = path
        for k in ("soffice", "pdftoppm", "powershell", "backend", "dpi", "workspace") + LIST_KEYS:
            env = os.environ.get(PREFIX + k.upper())
            if env:
                if k in LIST_KEYS:
                    self.values[k] = [os.path.expanduser(p) for p in env.split(os.pathsep) if p] \
                        + self.values.get(k, [])
                else:
                    self.values[k] = env
                self.source[k] = "$" + PREFIX + k.upper()

    def get(self, key, default=None):
        return self.values.get(key, default)

    # ---- tools -----------------------------------------------------------------------
    def soffice(self):
        return self._tool("soffice", ["soffice", "libreoffice"], _soffice_candidates())

    def pdftoppm(self):
        return self._tool("pdftoppm", ["pdftoppm"], [])

    def powershell(self):
        return self._tool("powershell", ["powershell", "pwsh"], [])

    def _tool(self, key, names, candidates):
        v = self.values.get(key)
        if v:
            found = shutil.which(v) or (v if os.path.exists(v) else None)
            if found:
                return found
            raise FileNotFoundError(f"{key} is set to {v!r} ({self.source.get(key)}), "
                                    "but that file does not exist")
        for n in names:
            found = shutil.which(n)
            if found:
                self.source.setdefault(key, "PATH")
                return found
        for c in candidates:
            for found in sorted(glob.glob(c)):
                if os.path.exists(found):
                    self.source.setdefault(key, "auto-detected")
                    return found
        return None

    # ---- folders ---------------------------------------------------------------------
    def font_dirs(self):
        """Configured font folders first, then the system and user font folders."""
        return [d for d in self.values.get("font_dirs", []) + _system_font_dirs() if os.path.isdir(d)]

    def theme_dirs(self):
        return [d for d in self.values.get("theme_dirs", []) if os.path.isdir(d)]

    def workspace(self):
        """The presentations folder, or None when not configured."""
        w = self.values.get("workspace")
        return os.path.abspath(os.path.expanduser(w)) if w else None

    def resolve_deck(self, arg, must_exist=True):
        """A presentation folder from a CLI argument: an existing path as given, else
        WORKSPACE/arg for a bare name."""
        if os.path.exists(arg) or not must_exist and (os.sep in arg or "/" in arg or not self.workspace()):
            return os.path.abspath(arg)
        ws = self.workspace()
        if ws and os.sep not in arg and "/" not in arg:
            p = os.path.join(ws, arg)
            if os.path.exists(p) or not must_exist:
                return p
        return os.path.abspath(arg)


def _soffice_candidates():
    """Usual LibreOffice install locations, used only when soffice is not on PATH."""
    p = platform()
    if p == "macos":
        return ["/Applications/LibreOffice*.app/Contents/MacOS/soffice",
                os.path.expanduser("~/Applications/LibreOffice*.app/Contents/MacOS/soffice")]
    if p == "windows":
        roots = [os.environ.get(v) for v in ("ProgramFiles", "ProgramFiles(x86)", "LOCALAPPDATA")]
        return [os.path.join(r, "LibreOffice*", "program", "soffice.exe") for r in roots if r]
    return ["/usr/lib/libreoffice/program/soffice", "/opt/libreoffice*/program/soffice",
            "/snap/bin/libreoffice"]


def _system_font_dirs():
    p = platform()
    home = os.path.expanduser("~")
    if p == "macos":
        return [os.path.join(home, "Library", "Fonts"), "/Library/Fonts",
                "/System/Library/Fonts", "/System/Library/Fonts/Supplemental"]
    if p == "windows":
        win = os.environ.get("WINDIR", "C:\\Windows")
        local = os.environ.get("LOCALAPPDATA", os.path.join(home, "AppData", "Local"))
        return [os.path.join(local, "Microsoft", "Windows", "Fonts"), os.path.join(win, "Fonts")]
    return [os.path.join(home, ".local", "share", "fonts"), os.path.join(home, ".fonts"),
            "/usr/local/share/fonts", "/usr/share/fonts"]


def find_font_files(names, settings=None):
    """Font files for LibreOffice, looked up by file name (or glob) in the font folders.
    Absolute paths are used as they are. Missing fonts are skipped (the caller warns)."""
    settings = settings or Settings()
    found, missing = [], []
    for name in names:
        if os.path.isabs(name):
            (found if os.path.exists(name) else missing).append(name)
            continue
        hits = []
        for d in settings.font_dirs():
            hits = glob.glob(os.path.join(d, "**", name), recursive=True)
            if hits:
                break
        if hits:
            found.extend(sorted(hits))
        else:
            missing.append(name)
    return found, missing


_FONT_EXT = (".ttf", ".otf", ".ttc", ".otc", ".dfont")
_font_index = None


def font_installed(family, settings=None):
    """Best-effort check that a font family is installed: a font file whose name contains
    the family name (spaces ignored, e.g. 'Avenir Next' -> AvenirNext*.ttc), or fc-list."""
    global _font_index
    if not family:
        return True
    if _font_index is None:
        names = []
        for d in (settings or Settings()).font_dirs():
            for root, _, files in os.walk(d):
                names += [f.lower() for f in files if f.lower().endswith(_FONT_EXT)]
        fams = ""
        fc = shutil.which("fc-list")
        if fc:
            import subprocess
            try:
                fams = subprocess.run([fc, ":", "family"], capture_output=True, text=True, timeout=20).stdout.lower()
            except Exception:
                pass
        _font_index = (names, fams)
    names, fams = _font_index
    key = family.lower().replace(" ", "")
    words = family.lower().split()
    if any(key in n.replace(" ", "").replace("-", "").replace("_", "") for n in names):
        return True
    if family.lower() in fams:
        return True
    # "Montserrat ExtraBold" is a face of the "Montserrat" family
    return len(words) > 1 and font_installed(" ".join(words[:-1]), settings) if words[-1] in (
        "bold", "semibold", "demibold", "extrabold", "black", "light", "medium", "regular", "thin",
        "heavy", "book") or words[-1].endswith("bold") else False
