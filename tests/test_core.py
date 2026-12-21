"""Fast checks without rendering: python -m unittest discover -s tests"""
import os
import tempfile
import unittest

from pptx import Presentation

from create_presentation import Deck, DeckError, R, Theme, block, markup, plain
from create_presentation.latex import parse as latex
from create_presentation import blocks as B
from create_presentation.source import build_file, load, registry_scope
from create_presentation.mathml import frac, hat, mr, sub
from create_presentation.specimen import build_specimen
from create_presentation.themegen import contrast, dump_toml, from_template, new_theme


class Markup(unittest.TestCase):
    def test_spans(self):
        runs = markup("a **b** *c* ==d== !!e!!")
        self.assertEqual([t for t, _ in runs], ["a ", "b", " ", "c", " ", "d", " ", "e"])
        self.assertTrue(runs[1][1]["bold"])
        self.assertTrue(runs[3][1]["italic"])
        self.assertEqual(runs[5][1]["color"], "accent")
        self.assertEqual(runs[7][1]["color"], "warm")

    def test_plain_keeps_stars_in_math(self):
        self.assertEqual(plain("2 * 3 = 6"), "2 * 3 = 6")
        self.assertEqual(plain([R("x"), R("y")]), "xy")


class Themes(unittest.TestCase):
    def test_builtin_and_extends(self):
        blue, night = Theme("blue"), Theme("night")
        self.assertEqual(night.grid.body_top, blue.grid.body_top)     # inherited
        self.assertNotEqual(night.color("background"), blue.color("background"))
        self.assertEqual(blue.color("#abcdef"), "ABCDEF")
        with self.assertRaises(ValueError):
            blue.color("nonsense")

    def test_new_theme_roundtrip(self):
        with tempfile.TemporaryDirectory() as d:
            p = new_theme("copy", base="night", out=d)
            self.assertEqual(Theme(p).color("accent"), Theme("night").color("accent"))
            p2 = new_theme("ext", base="blue", out=d, extends=True)
            self.assertEqual(Theme(p2).name, "ext")

    def test_dump_toml(self):
        self.assertIn('[a.b]\nx = "y"', dump_toml({"a": {"b": {"x": "y"}}}))

    def test_contrast(self):
        self.assertAlmostEqual(contrast("000000", "FFFFFF"), 21, places=0)


class Building(unittest.TestCase):
    def test_deck_pages_notes_speech(self):
        with tempfile.TemporaryDirectory() as d:
            deck = Deck(theme="blue", lang="ru", base_dir=d)
            deck.title("T", speech="Привет мир")
            s = deck.content("C", source="Src", speech="Раз два три", notes=["n1"])
            s.text(s.body, "**x**")
            s.equation(s.body, frac("1", "n") + sub(hat("y"), "i"))
            deck.references(["A. *B.* C."])
            r = deck.build(d, render=False)
            prs = Presentation(r["pptx"])
            self.assertEqual(len(prs.slides), 3)
            self.assertIn("n1", prs.slides[1].notes_slide.notes_text_frame.text)
            md = open(r["speech"], encoding="utf-8").read()
            self.assertIn("Текст выступления", md)
            self.assertIn("A. B. C.", md)

    def test_specimen_builds(self):
        with tempfile.TemporaryDirectory() as d:
            r = build_specimen("night", d, render=False)
            self.assertEqual(len(Presentation(r["pptx"]).slides), 10)

    def test_template_roundtrip(self):
        import sys
        sys.path.insert(0, os.path.join(os.path.dirname(__file__), "..", "examples", "brand-template"))
        import make_template
        with tempfile.TemporaryDirectory() as d:
            src = make_template.main()
            try:
                path, _ = from_template(src, name="t", out=d)
            finally:
                os.remove(src)
            deck = Deck(theme=path, base_dir=d)
            deck.clone(1, text={"Title": "X"})
            deck.content("Y", source="s")
            r = deck.build(d, render=False)
            prs = Presentation(r["pptx"])
            self.assertEqual(len(prs.slides), 2)        # the template's samples are dropped
            self.assertIn("X", [sh.text_frame.text for sh in prs.slides[0].shapes if sh.has_text_frame])

    def test_math_forms(self):
        e = mr("a") + frac("1", "n")
        self.assertIn("<m:f>", e.omml)
        self.assertIn(r"\frac{1}{n}", e.latex)
        self.assertEqual(e.text, "a1/n")


HERE = os.path.dirname(os.path.abspath(__file__))
EXAMPLES = os.path.join(HERE, "..", "examples")


def _write(d, text, name="deck.yaml"):
    p = os.path.join(d, name)
    with open(p, "w", encoding="utf-8") as f:
        f.write(text)
    return p


class DeckFiles(unittest.TestCase):
    def test_examples_build(self):
        for ex in ("quickstart", "lecture-ru", "article-talk"):
            with self.subTest(ex), tempfile.TemporaryDirectory() as d:
                r = build_file(os.path.join(EXAMPLES, ex, "deck.yaml"), render=False, out_dir=d)
                self.assertTrue(os.path.exists(r["pptx"]))

    def test_vars_layout_and_runs(self):
        with tempfile.TemporaryDirectory() as d:
            p = _write(d, """
vars: {src: "Doe (2025)"}
slides:
  - content: Hello
    source: "${src}, §1"
    body:
      cols:
        widths: [2, 1]
        items:
          - text: [{text: "a ", bold: true}, {text: b}]
          - rows: [spacer, {card: X, height: 1}]
    takeaway: "==done=="
""")
            deck = load(p)
            self.assertEqual(deck.slides[0].source, "Doe (2025), §1")

    def test_errors_point_to_the_place(self):
        with tempfile.TemporaryDirectory() as d:
            p = _write(d, "slides:\n  - content: T\n    body:\n      - card: X\n        titel: Y\n")
            with self.assertRaises(DeckError) as e:
                load(p)
            self.assertIn("slide 1", str(e.exception))
            self.assertIn("did you mean 'title'", str(e.exception))
            p = _write(d, "slides:\n  - content: T\n    body: {stat: [1]}\n")
            with self.assertRaises(DeckError) as e:
                load(p)
            self.assertIn("did you mean 'stats'", str(e.exception))
            p = _write(d, "themes: blue\nslides: [x]\n")
            with self.assertRaises(DeckError) as e:
                load(p)
            self.assertIn("did you mean 'theme'", str(e.exception))

    def test_custom_blocks_are_scoped(self):
        with tempfile.TemporaryDirectory() as d:
            _write(d, "from create_presentation import block\n\n"
                      "@block('card', main='title')\n"
                      "def card(s, box, title):\n"
                      "    s.text(box, 'custom ' + title)\n", "blocks.py")
            p = _write(d, "slides:\n  - content: T\n    source: s\n    body: {card: X}\n")
            with registry_scope():
                deck = load(p)
                texts = [sh.text_frame.text for sh in deck.slides[0].raw.shapes if sh.has_text_frame]
                self.assertIn("custom X", texts)
            self.assertIn("tone", B.BLOCKS["card"].signature())      # built-in restored

    def test_latex(self):
        e = latex(r"\mathrm{MAE} = \frac{1}{n}\sum_{i=1}^{n} |y_i - \hat{y}_i|")
        self.assertIn("<m:nary>", e.omml)
        self.assertIn(r"\frac{1}{n}", e.latex)
        self.assertTrue(e.text.startswith("MAE"))
        with self.assertRaises(ValueError):
            latex(r"\unknowncmd{x}")

    def test_api_doc_block_example(self):
        @block("timeline_test", main="events")
        def timeline(s, box, events, color="accent", size=14):
            x, y, w, h = box
            mid = y + h / 2
            s.line(x, mid, x + w, mid, color="rule", width=2)
            step = w / len(events)
            for i, (year, label) in enumerate(events):
                cx = x + step * (i + 0.5)
                s.oval(cx, mid, 0.22, color)
                s.text((cx - step / 2, mid - 0.7, step, 0.4), f"**{year}**", size=size, align="center")
        with tempfile.TemporaryDirectory() as d, registry_scope():
            p = _write(d, "slides:\n  - content: T\n    source: s\n    body: {timeline_test: [[2019, a], [2020, b]]}\n")
            load(p)
        B.BLOCKS.pop("timeline_test", None)


if __name__ == "__main__":
    unittest.main()
