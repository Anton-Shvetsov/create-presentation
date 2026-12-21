"""Custom blocks for this deck. Loaded automatically because it sits next to deck.yaml."""
from create_presentation import block


@block("error_bars", main="values")
def error_bars(s, box, values, color="accent", outlier=1.0, outlier_color="warm"):
    """Vertical bars for signed errors around a zero line; |value| > outlier is highlighted."""
    x, y, w, h = box
    mid = y + h / 2
    top = max(abs(v) for v in values) or 1
    step = w / len(values)
    s.line(x, mid, x + w, mid, color="muted")
    for i, v in enumerate(values):
        bh = abs(v) / top * (h / 2 - 0.3)
        c = outlier_color if abs(v) > outlier else color
        s.rect((x + step * i + step * 0.25, mid - bh if v > 0 else mid, step * 0.5, bh), c)
        s.text((x + step * i, mid + (0.1 if v > 0 else -0.4), step, 0.3), str(v).replace(".", ","),
               size=12, color="muted", align="center")
