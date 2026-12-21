"""create-presentation: presentations assembled from blocks, with themes, brand
templates, speaker notes, a speech file and PDF/PNG rendering.

A presentation is a deck file (deck.yaml) built with `create-presentation build DIR`;
the same blocks are available from Python:

    from create_presentation import Deck, R
    deck = Deck(theme="blue", lang="en")
    s = deck.content("Title", source="Author (2025)", speech="...")
    s.text(s.body, "Hello **world**")
    deck.build("out")

See README.md and docs/ for the full guide.
"""
from . import geometry, mathml
from .blocks import DeckError, block, render
from .deck import Deck
from .geometry import at, center, cols, grid, inset, rows
from .mathml import M
from .slide import Slide
from .text import R, markup, plain
from .theme import Theme, builtin_themes
from .source import build_file, load, slide_type

__all__ = ["Deck", "Slide", "Theme", "R", "M", "markup", "plain", "cols", "rows", "grid", "inset",
           "at", "center", "geometry", "mathml", "builtin_themes", "block", "slide_type", "render",
           "load", "build_file", "DeckError"]
__version__ = "0.1.0"
