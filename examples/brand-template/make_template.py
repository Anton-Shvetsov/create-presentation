"""Makes brand.pptx: a stand-in for a designer's template (one designed title slide with
a colour band and a logo, plus the default layouts). Real templates come from designers;
this one only exists so the example runs anywhere."""
import os

from PIL import Image, ImageDraw
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.util import Inches, Pt

HERE = os.path.dirname(os.path.abspath(__file__))
INK, BRAND, SECOND = "1B1B1F", "0B6E4F", "E3A72F"


def logo(path):
    im = Image.new("RGBA", (240, 240), (0, 0, 0, 0))
    d = ImageDraw.Draw(im)
    d.ellipse((10, 10, 230, 230), fill="#" + BRAND)
    d.rectangle((95, 50, 145, 190), fill="#" + SECOND)
    im.save(path)


def main():
    prs = Presentation()
    prs.slide_width, prs.slide_height = Inches(13.333), Inches(7.5)
    png = os.path.join(HERE, "build-logo.png")
    logo(png)
    for title, sub in (("Presentation title", "Subtitle of the talk"), ("Section title", "")):
        s = prs.slides.add_slide(prs.slide_layouts[6])
        band = s.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, Inches(4.2), prs.slide_height)
        band.fill.solid(); band.fill.fore_color.rgb = RGBColor.from_string(BRAND); band.line.fill.background()
        s.shapes.add_picture(png, Inches(12.2), Inches(0.35), height=Inches(0.7))
        tb = s.shapes.add_textbox(Inches(4.8), Inches(2.6), Inches(7.8), Inches(1.4))
        tb.name = "Title"
        r = tb.text_frame.paragraphs[0].add_run(); r.text = title
        r.font.size = Pt(40); r.font.bold = True; r.font.name = "Georgia"
        r.font.color.rgb = RGBColor.from_string(BRAND)
        tb = s.shapes.add_textbox(Inches(4.8), Inches(4.1), Inches(7.8), Inches(0.8))
        tb.name = "Subtitle"
        r = tb.text_frame.paragraphs[0].add_run(); r.text = sub or " "
        r.font.size = Pt(20); r.font.name = "Georgia"; r.font.color.rgb = RGBColor.from_string(INK)
        body = s.shapes.add_textbox(Inches(4.8), Inches(5.2), Inches(7.8), Inches(1.0))
        r = body.text_frame.paragraphs[0].add_run(); r.text = "Speaker name · Venue · Date"
        r.font.size = Pt(14); r.font.name = "Georgia"; r.font.color.rgb = RGBColor.from_string(SECOND)
        body.name = "Meta"
    out = os.path.join(HERE, "brand.pptx")
    prs.save(out)
    os.remove(png)
    return out


if __name__ == "__main__":
    print(main())
