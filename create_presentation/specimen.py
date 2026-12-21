"""The specimen deck (specimen.yaml): every slide type and block in a given theme.

    create-presentation theme preview blue --out /tmp/blue-preview

Use it after creating or converting a theme, and look at the PNGs in OUT/build/render.
specimen.yaml is also a compact, working reference of the deck-file format.
"""
import os

from PIL import Image, ImageDraw

from .source import build_file
from .theme import Theme

SPECIMEN = os.path.join(os.path.dirname(os.path.abspath(__file__)), "specimen.yaml")


def _sample_picture(path, theme):
    """A generated picture, so the specimen needs no files."""
    w, h = 1200, 800
    im = Image.new("RGB", (w, h), "#" + theme.color("box"))
    d = ImageDraw.Draw(im)
    for i in range(8):
        r = 60 + i * 45
        d.ellipse((w / 2 - r, h / 2 - r, w / 2 + r, h / 2 + r), outline="#" + theme.color("accent"), width=6)
    d.rectangle((0, h - 120, w, h), fill="#" + theme.color("warm"))
    im.save(path)
    return path


def build_specimen(theme="blue", out_dir="specimen", lang="en", render=True, logo=None):
    out_dir = os.path.abspath(out_dir)
    os.makedirs(os.path.join(out_dir, "build"), exist_ok=True)
    th = Theme(theme)
    pic = _sample_picture(os.path.join(out_dir, "build", "sample.png"), th)
    overrides = {"theme": th.path or theme, "lang": lang}
    if logo:
        overrides["logo"] = os.path.abspath(logo)
    return build_file(SPECIMEN, render=render, overrides=overrides, out_dir=out_dir,
                      vars={"picture": pic, "theme_name": th.name})
