"""Boxes: every element is placed in a box ``(x, y, w, h)`` in inches.

``slide.body`` is the content band of a content slide; split it instead of computing
coordinates by hand::

    left, right = cols(s.body, 2, widths=[1, 1])
    top, bottom = rows(right, 2, heights=[2, 1])
"""


def cols(box, n=2, gap=0.3, widths=None):
    """n boxes side by side inside `box`; `widths` are relative weights."""
    x, y, w, h = box
    widths = widths or [1] * n
    free = w - gap * (len(widths) - 1)
    out, cx = [], x
    for k in widths:
        cw = free * k / sum(widths)
        out.append((cx, y, cw, h))
        cx += cw + gap
    return out


def rows(box, n=2, gap=0.3, heights=None):
    """n boxes stacked inside `box`; `heights` are relative weights."""
    x, y, w, h = box
    heights = heights or [1] * n
    free = h - gap * (len(heights) - 1)
    out, cy = [], y
    for k in heights:
        ch = free * k / sum(heights)
        out.append((x, cy, w, ch))
        cy += ch + gap
    return out


def grid(box, ncols, nrows, gap=0.3):
    """ncols x nrows boxes, row by row."""
    return [c for r in rows(box, nrows, gap) for c in cols(r, ncols, gap)]


def inset(box, left, top=None, right=None, bottom=None):
    """`box` shrunk by the given margins: one value = all sides, two = [x, y],
    four = [left, top, right, bottom]. Negative values grow the box."""
    if top is not None and right is None and bottom is None:      # [x, y]
        right, bottom = left, top
    top = left if top is None else top
    right = left if right is None else right
    bottom = top if bottom is None else bottom
    x, y, w, h = box
    return (x + left, y + top, w - left - right, h - top - bottom)


def at(box, dx=0.0, dy=0.0, w=None, h=None):
    """A box relative to `box`'s top-left corner (default: the rest of the box)."""
    x, y, bw, bh = box
    return (x + dx, y + dy, bw - dx if w is None else w, bh - dy if h is None else h)


def center(box):
    x, y, w, h = box
    return x + w / 2, y + h / 2
