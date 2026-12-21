"""Render a .pptx to PDF and per-slide PNG previews.

Backends:

* ``libreoffice`` — any OS. Headless LibreOffice with a throw-away profile; the theme's
  font files are copied into that profile, because headless LibreOffice does not always
  see the system fonts (macOS). PNGs come from Poppler ``pdftoppm`` (or ``pypdfium2`` if
  installed).
* ``powerpoint`` — Windows with Microsoft PowerPoint, through COM (PowerShell). Exact
  PowerPoint rendering; the file must not be open in PowerPoint.
* ``auto`` — PowerPoint on Windows when present, otherwise LibreOffice.

Tool locations come from settings.py (run ``create-presentation setup`` once).
"""
import glob
import os
import re
import shutil
import subprocess
import tempfile
from pathlib import Path

from . import settings as _settings

PS1 = os.path.join(os.path.dirname(os.path.abspath(__file__)), "render_powerpoint.ps1")


class RenderError(RuntimeError):
    pass


def _has_powerpoint(cfg):
    if _settings.platform() != "windows" or not cfg.powershell():
        return False
    try:
        import winreg  # noqa: F401
        with winreg.OpenKey(winreg.HKEY_CLASSES_ROOT, "PowerPoint.Application"):
            return True
    except Exception:
        return False


def choose_backend(backend=None, cfg=None):
    cfg = cfg or _settings.Settings()
    backend = (backend or cfg.get("backend") or "auto").lower()
    if backend != "auto":
        return backend
    if _has_powerpoint(cfg):
        return "powerpoint"
    if cfg.soffice():
        return "libreoffice"
    raise RenderError("no renderer found: install LibreOffice (or PowerPoint on Windows) and run "
                      "`create-presentation setup`, or set CREATE_PRESENTATION_SOFFICE")


def render(pptx, out_dir=None, backend=None, png=True, font_files=(), dpi=None, png_dir=None):
    """Write OUT_DIR/<name>.pdf and, if png, PNG_DIR/slide-NN.png (default
    OUT_DIR/build/render). Returns {'pdf': path, 'png': [paths], 'backend': name}."""
    cfg = _settings.Settings()
    pptx = os.path.abspath(pptx)
    out_dir = os.path.abspath(out_dir or os.path.dirname(pptx))
    png_dir = os.path.abspath(png_dir or os.path.join(out_dir, "build", "render"))
    os.makedirs(out_dir, exist_ok=True)
    pdf = os.path.join(out_dir, Path(pptx).stem + ".pdf")
    dpi = int(dpi or cfg.get("dpi") or 110)
    backend = choose_backend(backend, cfg)
    if backend == "none":
        return {"pdf": None, "png": [], "backend": "none"}
    if png:
        os.makedirs(png_dir, exist_ok=True)
        for f in glob.glob(os.path.join(png_dir, "slide-*.png")):
            os.remove(f)
    pngs = []
    if backend == "powerpoint":
        pngs = _powerpoint(cfg, pptx, pdf, png_dir if png else None, dpi)
    elif backend == "libreoffice":
        _libreoffice(cfg, pptx, out_dir, font_files)
        if png:
            pngs = pdf_to_png(pdf, png_dir, dpi, cfg)
    else:
        raise RenderError(f"unknown backend {backend!r} (auto, libreoffice, powerpoint, none)")
    if not os.path.exists(pdf):
        raise RenderError(f"PDF export failed: {pdf} was not written")
    print(f"pdf:    {pdf}  ({backend})")
    if pngs:
        print(f"png:    {png_dir}  ({len(pngs)} slides)")
    return {"pdf": pdf, "png": pngs, "backend": backend}


def _libreoffice(cfg, pptx, out_dir, font_files):
    soffice = cfg.soffice()
    if not soffice:
        raise RenderError("LibreOffice not found: install it, then run `create-presentation setup` "
                          "or set CREATE_PRESENTATION_SOFFICE")
    fonts, missing = _settings.find_font_files(font_files, cfg)
    for m in missing:
        print(f"warning: font file {m!r} not found in {cfg.font_dirs()}; LibreOffice will substitute it")
    with tempfile.TemporaryDirectory() as profile:
        if fonts:
            d = Path(profile) / "user" / "fonts"
            d.mkdir(parents=True)
            for f in fonts:
                shutil.copy(f, d)
        cmd = [soffice, "-env:UserInstallation=" + Path(profile).as_uri(), "--headless",
               "--convert-to", "pdf", "--outdir", out_dir, pptx]
        r = subprocess.run(cmd, capture_output=True, text=True)
        if r.returncode != 0:
            raise RenderError(f"LibreOffice failed ({r.returncode}):\n{r.stdout}\n{r.stderr}")


def pdf_to_png(pdf, png_dir, dpi=110, cfg=None):
    """slide-NN.png for each PDF page, with pdftoppm or pypdfium2."""
    cfg = cfg or _settings.Settings()
    os.makedirs(png_dir, exist_ok=True)
    tool = cfg.pdftoppm()
    if tool:
        subprocess.run([tool, "-r", str(dpi), "-png", pdf, os.path.join(png_dir, "slide")], check=True)
        return _normalise(png_dir, r"slide-(\d+)\.png$")
    try:
        import pypdfium2 as pdfium
    except ImportError:
        print("warning: no PNG previews: install Poppler (pdftoppm) or `pip install pypdfium2`")
        return []
    doc = pdfium.PdfDocument(pdf)
    out = []
    for i in range(len(doc)):
        p = os.path.join(png_dir, f"slide-{i + 1:02d}.png")
        doc[i].render(scale=dpi / 72).to_pil().save(p)
        out.append(p)
    return out


def _normalise(png_dir, pattern):
    """Rename exported images to slide-01.png, slide-02.png, ... (sorted by number)."""
    rx = re.compile(pattern, re.I)
    found = sorted(((int(m.group(1)), f) for f in os.listdir(png_dir) if (m := rx.search(f))))
    out = []
    for n, f in found:
        dst = os.path.join(png_dir, f"slide-{n:02d}.png")
        src = os.path.join(png_dir, f)
        if src != dst:
            os.replace(src, dst)
        out.append(dst)
    return out


def _powerpoint(cfg, pptx, pdf, png_dir, dpi):
    ps = cfg.powershell()
    if not ps:
        raise RenderError("PowerShell not found (the powerpoint backend works on Windows only)")
    from pptx import Presentation
    prs = Presentation(pptx)
    width = int(prs.slide_width / 914400 * dpi)
    height = int(prs.slide_height / 914400 * dpi)
    cmd = [ps, "-NoProfile", "-ExecutionPolicy", "Bypass", "-File", PS1, "-Pptx", pptx, "-Pdf", pdf,
           "-Width", str(width), "-Height", str(height)]
    tmp = None
    if png_dir:
        tmp = tempfile.mkdtemp()
        cmd += ["-PngDir", tmp]
    r = subprocess.run(cmd, capture_output=True, text=True)
    if r.returncode != 0:
        raise RenderError(f"PowerPoint export failed:\n{r.stdout}\n{r.stderr}")
    if not png_dir:
        return []
    # PowerPoint names the files after the UI language (Slide1.PNG, Слайд1.PNG, ...)
    for f in os.listdir(tmp):
        m = re.search(r"(\d+)\.png$", f, re.I)
        if m:
            shutil.move(os.path.join(tmp, f), os.path.join(png_dir, f"slide-{int(m.group(1)):02d}.png"))
    shutil.rmtree(tmp, ignore_errors=True)
    return sorted(glob.glob(os.path.join(png_dir, "slide-*.png")))
