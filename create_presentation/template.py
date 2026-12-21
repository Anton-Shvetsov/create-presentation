"""Working with a designer's .pptx template: layouts, sample slides, shape lookup,
cloning and a human/agent-readable inventory (``create-presentation inspect``)."""
import copy

from PIL import Image
from pptx import Presentation
from pptx.oxml.ns import qn
from pptx.util import Emu

_SKIP_RELS = ("/slideLayout", "/notesSlide", "/comments", "/tags")
EMU_IN = 914400


def layout_by_name(prs, name):
    for lay in prs.slide_layouts:
        if lay.name == name:
            return lay
    names = ", ".join(repr(l.name) for l in prs.slide_layouts)
    raise KeyError(f"no layout named {name!r}; layouts: {names}")


def emptiest_layout(prs):
    """The layout with the fewest placeholders, preferring one called Blank / Пустой."""
    lays = list(prs.slide_layouts)
    for lay in lays:
        if lay.name.lower() in ("blank", "пустой слайд", "пустой"):
            return lay
    return min(lays, key=lambda l: len(l.placeholders))


def iter_shapes(container):
    """All shapes, descending into groups."""
    for sh in container.shapes:
        yield sh
        if sh.shape_type == 6:        # MSO_SHAPE_TYPE.GROUP
            yield from iter_shapes(sh)


def find_shape(slide, name):
    for sh in iter_shapes(slide):
        if sh.name == name:
            return sh
    names = ", ".join(repr(s.name) for s in iter_shapes(slide))
    raise KeyError(f"no shape named {name!r} on this slide; shapes: {names}")


def clone_slide(prs, src):
    """Deep copy of all shapes of `src` onto a new slide with the same layout. Pictures
    keep pointing at the same media; notes and comments are not copied, so `src` can be
    deleted afterwards."""
    dst = prs.slides.add_slide(src.slide_layout)
    for sh in list(dst.shapes):
        sh._element.getparent().remove(sh._element)
    rid_map = {}
    for rid, rel in src.part.rels.items():
        if rel.reltype.endswith(_SKIP_RELS):
            continue
        if rel.is_external:
            rid_map[rid] = dst.part.rels.get_or_add_ext_rel(rel.reltype, rel.target_ref)
        else:
            rid_map[rid] = dst.part.relate_to(rel.target_part, rel.reltype)
    for ch in src.shapes._spTree:
        if ch.tag.endswith("}nvGrpSpPr") or ch.tag.endswith("}grpSpPr"):
            continue
        dst.shapes._spTree.append(copy.deepcopy(ch))
    for el in dst.shapes._spTree.iter():
        for a in ("embed", "link", "id", "pict", "dm", "lo", "qs", "cs"):
            qa = qn("r:" + a)
            if qa in el.attrib and el.attrib[qa] in rid_map:
                el.attrib[qa] = rid_map[el.attrib[qa]]
    bg = src._element.cSld.find(qn("p:bg"))
    if bg is not None:
        dst._element.cSld.insert(0, copy.deepcopy(bg))
    return dst


def replace_picture(slide, old, path):
    """Put the image at `path` into the frame of picture `old`, cropped to fill it,
    at the same place in the z-order."""
    left, top, width, height = old.left, old.top, old.width, old.height
    pic = slide.shapes.add_picture(path, left, top, width, height)
    iw, ih = Image.open(path).size
    ar_img, ar_box = iw / ih, width / height
    if ar_img > ar_box:
        c = (1 - ar_box / ar_img) / 2; pic.crop_left = pic.crop_right = c
    else:
        c = (1 - ar_img / ar_box) / 2; pic.crop_top = pic.crop_bottom = c
    old._element.addprevious(pic._element)
    blip = old._element.find(".//" + qn("a:blip"))
    rid = blip.get(qn("r:embed")) if blip is not None else None
    old._element.getparent().remove(old._element)
    if rid:
        slide.part.drop_rel(rid)
    return pic


def _box(sh):
    try:
        return tuple(round((v or 0) / EMU_IN, 2) for v in (sh.left, sh.top, sh.width, sh.height))
    except Exception:
        return None


def _kind(sh):
    if sh.is_placeholder:
        pf = sh.placeholder_format
        return f"placeholder idx={pf.idx} type={pf.type}"
    try:
        return str(sh.shape_type).split(".")[-1].split(" ")[0].lower()
    except Exception:
        return "shape"


def describe(path, text_len=60):
    """Lines describing a .pptx: size, layouts with placeholders, slides with shapes."""
    prs = Presentation(path)
    out = [f"{path}", f"slide size: {prs.slide_width / EMU_IN:.3f} x {prs.slide_height / EMU_IN:.3f} in", ""]
    out.append("LAYOUTS (use the name in Deck.content(layout=...) or [template] content_layout)")
    for i, lay in enumerate(prs.slide_layouts, 1):
        out.append(f"  {i:2d}. {lay.name!r}  ({len(lay.placeholders)} placeholders)")
        for ph in lay.placeholders:
            out.append(f"        idx={ph.placeholder_format.idx:<3} {str(ph.placeholder_format.type):<20} "
                       f"{ph.name!r} at {_box(ph)}")
    out.append("")
    out.append("SLIDES (use the number in Deck.clone(n, ...) and shape names in text=/images=/delete=;")
    out.append("        positions are inches; shapes inside a group use the group's own coordinates)")
    for n, s in enumerate(prs.slides, 1):
        out.append(f"  slide {n}: layout {s.slide_layout.name!r}")
        _shapes(s, out, "      ", text_len)
    return out


def _shapes(container, out, ind, text_len):
    for sh in container.shapes:
        txt = ""
        if sh.has_text_frame and sh.text_frame.text.strip():
            t = " / ".join(sh.text_frame.text.split("\n"))
            txt = "  text: " + repr(t[:text_len] + ("…" if len(t) > text_len else ""))
        out.append(f"{ind}{sh.name!r} [{_kind(sh)}] at {_box(sh)}{txt}")
        if sh.shape_type == 6:
            _shapes(sh, out, ind + "    ", text_len)
