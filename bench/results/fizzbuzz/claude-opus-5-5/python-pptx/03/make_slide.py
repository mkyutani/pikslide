"""Write fizzbuzz.pptx: a single slide holding a FizzBuzz flowchart.

Run with `python make_slide.py`. After building the slide the script checks
its own geometry (arrows end on outlines, no line crosses a shape or another
line, labels clear of lines and shapes, text inside its shape) and reports any
problem it finds.
"""

import math
import sys

from lxml import etree
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_CONNECTOR, MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, MSO_AUTO_SIZE, PP_ALIGN
from pptx.oxml.ns import qn
from pptx.util import Emu, Inches, Pt

OUT = "fizzbuzz.pptx"

# ---------------------------------------------------------------- style
SLIDE_W, SLIDE_H = 13.333, 7.5  # inches, 16:9
FONT = "Calibri"
SHAPE_PT = 16  # text inside shapes
LABEL_PT = 13  # yes / no labels
TEXT = RGBColor(0x1F, 0x1F, 0x1F)
LINE = RGBColor(0x40, 0x40, 0x40)
LINE_PT = 1.5
OUTLINE_PT = 1.25
FILL = {
    "oval": RGBColor(0xD9, 0xEA, 0xD3),
    "rect": RGBColor(0xDD, 0xEB, 0xF7),
    "diamond": RGBColor(0xFF, 0xF2, 0xCC),
    "para": RGBColor(0xFC, 0xE4, 0xD6),
}
MSO = {
    "oval": MSO_SHAPE.OVAL,
    "rect": MSO_SHAPE.RECTANGLE,
    "diamond": MSO_SHAPE.DIAMOND,
    "para": MSO_SHAPE.PARALLELOGRAM,
}
PARA_ADJ = 0.25  # parallelogram slant: offset = PARA_ADJ * min(w, h)

# ---------------------------------------------------------------- layout
MARGIN_Y = 0.22  # space above Start and below i = i + 1
DIAMOND_W, DIAMOND_H = 2.6, 0.76
BOX_H = 0.48  # ovals, rectangles, parallelograms
PRINT_W = 2.5  # the three prints on the right
GAP_TO_PRINT = 1.35  # diamond's right vertex to a print's left edge
JOIN_PAD = 0.45  # print's right edge to the joining line
LOOP_PAD = 0.55  # diamond's left vertex to the loop-back line
LABEL_OFF = 0.10  # label's distance from its arrow

COLUMN = [  # key, kind, width, height, text
    ("start", "oval", 1.5, BOX_H, "Start"),
    ("init", "rect", 1.8, BOX_H, "i = 1"),
    ("cond", "diamond", DIAMOND_W, DIAMOND_H, "i <= 100"),
    ("m15", "diamond", DIAMOND_W, DIAMOND_H, "i % 15 == 0"),
    ("m3", "diamond", DIAMOND_W, DIAMOND_H, "i % 3 == 0"),
    ("m5", "diamond", DIAMOND_W, DIAMOND_H, "i % 5 == 0"),
    ("printi", "para", 2.0, BOX_H, "print i"),
    ("inc", "rect", 1.8, BOX_H, "i = i + 1"),
]
PRINTS = [  # diamond, print key, text
    ("m15", "pfb", 'print "FizzBuzz"'),
    ("m3", "pf", 'print "Fizz"'),
    ("m5", "pb", 'print "Buzz"'),
]


class Box:
    """A flowchart shape's geometry, in inches."""

    def __init__(self, kind, cx, cy, w, h, text):
        self.kind, self.cx, self.cy, self.w, self.h, self.text = kind, cx, cy, w, h, text

    l = property(lambda s: s.cx - s.w / 2)
    r = property(lambda s: s.cx + s.w / 2)
    t = property(lambda s: s.cy - s.h / 2)
    b = property(lambda s: s.cy + s.h / 2)
    off = property(lambda s: PARA_ADJ * min(s.w, s.h))

    # Points on the outline, where arrows start and end.
    def top(self):
        return (self.cx, self.t)

    def bottom(self):
        return (self.cx, self.b)

    def left(self):  # parallelogram: middle of the slanted left side
        return (self.l + (self.off / 2 if self.kind == "para" else 0), self.cy)

    def right(self):
        return (self.r - (self.off / 2 if self.kind == "para" else 0), self.cy)

    def polygon(self):
        l, r, t, b, cx, cy = self.l, self.r, self.t, self.b, self.cx, self.cy
        if self.kind == "diamond":
            return [(cx, t), (r, cy), (cx, b), (l, cy)]
        if self.kind == "para":
            return [(l, b), (l + self.off, t), (r, t), (r - self.off, b)]
        if self.kind == "oval":
            n = 72
            return [(cx + self.w / 2 * math.cos(2 * math.pi * k / n),
                     cy + self.h / 2 * math.sin(2 * math.pi * k / n)) for k in range(n)]
        return [(l, t), (r, t), (r, b), (l, b)]


def layout():
    """Place every shape, line and label. Returns (boxes, paths, labels)."""
    boxes = {}
    gap = (SLIDE_H - 2 * MARGIN_Y - sum(c[3] for c in COLUMN)) / (len(COLUMN) - 1)

    # Horizontal extent, measured from the column's centre line (x = 0).
    loop_x0 = -DIAMOND_W / 2 - LOOP_PAD
    print_cx0 = DIAMOND_W / 2 + GAP_TO_PRINT + PRINT_W / 2
    join_x0 = print_cx0 + PRINT_W / 2 - PARA_ADJ * BOX_H / 2 + JOIN_PAD
    col_x = SLIDE_W / 2 - (loop_x0 + join_x0) / 2  # centre the drawing
    loop_x, print_cx, join_x = col_x + loop_x0, col_x + print_cx0, col_x + join_x0

    y = MARGIN_Y
    for key, kind, w, h, text in COLUMN:
        boxes[key] = Box(kind, col_x, y + h / 2, w, h, text)
        y += h + gap
    boxes["end"] = Box("oval", print_cx, boxes["cond"].cy, 1.5, BOX_H, "End")
    for d, p, text in PRINTS:
        boxes[p] = Box("para", print_cx, boxes[d].cy, PRINT_W, BOX_H, text)

    paths = []  # (group, points, arrow at end)
    labels = []  # (text, x, y, w, h) text box, top-left corner
    lw, lh = text_size("yes", LABEL_PT)
    lw_no, _ = text_size("no", LABEL_PT)

    # The column, top to bottom.
    keys = [c[0] for c in COLUMN]
    for a, b in zip(keys, keys[1:]):
        p0, p1 = boxes[a].bottom(), boxes[b].top()
        paths.append((f"down-{a}", [p0, p1], True))
        if boxes[a].kind == "diamond":
            text = "yes" if a == "cond" else "no"
            w = lw if text == "yes" else lw_no
            labels.append((text, p0[0] + LABEL_OFF, (p0[1] + p1[1]) / 2 - lh / 2, w, lh))

    # Right of the diamonds: End and the three prints.
    for d, target, text in [("cond", "end", "no")] + [(d, p, "yes") for d, p, _ in PRINTS]:
        p0, p1 = boxes[d].right(), boxes[target].left()
        paths.append((f"right-{d}", [p0, p1], True))
        w = lw if text == "yes" else lw_no
        labels.append((text, p0[0] + 0.14, p0[1] - LABEL_OFF + 0.02 - lh, w, lh))

    # The prints join into one line down the right side, into i = i + 1.
    fb, inc = boxes["pfb"], boxes["inc"]
    paths.append(("join", [fb.right(), (join_x, fb.cy), (join_x, inc.cy), inc.right()], True))
    for p in ("pf", "pb"):
        paths.append(("join", [boxes[p].right(), (join_x, boxes[p].cy)], False))

    # Loop back from i = i + 1, round the left side, into i <= 100.
    cond = boxes["cond"]
    paths.append(("loop", [inc.left(), (loop_x, inc.cy), (loop_x, cond.cy), cond.left()], True))
    return boxes, paths, labels


# ---------------------------------------------------------------- text size
_FONT_CACHE = {}


def text_size(text, pt):
    """Width and line height of one line of Calibri text, in inches.

    Measured with Carlito (metrically identical to Calibri) when Pillow and
    the font are present; otherwise a generous estimate."""
    try:
        from PIL import ImageFont

        if "f" not in _FONT_CACHE:
            try:
                font = ImageFont.truetype("/usr/share/fonts/truetype/crosextra/Carlito-Regular.ttf", 1000)
            except OSError:
                font = ImageFont.truetype("Carlito-Regular.ttf", 1000)
            _FONT_CACHE["f"] = font
        width = _FONT_CACHE["f"].getlength(text) / 1000 * pt / 72
    except Exception:  # noqa: BLE001 - fall back to an estimate
        width = len(text) * 0.55 * pt / 72
    return width + 0.04, 1.2 * pt / 72


# ---------------------------------------------------------------- pptx
def strip_style(shape):
    """Drop the theme style reference so nothing (shadows etc.) is inherited."""
    el = shape._element
    style = el.find(qn("p:style"))
    if style is not None:
        el.remove(style)


def style_line(shape, arrow):
    shape.line.color.rgb = LINE
    shape.line.width = Pt(LINE_PT)
    if arrow:
        ln = shape.line._get_or_add_ln()
        tail = etree.SubElement(ln, qn("a:tailEnd"))
        tail.set("type", "triangle")
        tail.set("w", "med")
        tail.set("len", "med")


def set_text(tf, text, pt):
    tf.word_wrap = False
    tf.auto_size = MSO_AUTO_SIZE.NONE
    tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    p = tf.paragraphs[0]
    p.alignment = PP_ALIGN.CENTER
    run = p.add_run()
    run.text = text
    run.font.name = FONT
    run.font.size = Pt(pt)
    run.font.color.rgb = TEXT


def emu(v):
    return Emu(int(round(v * 914400)))


def build(boxes, paths, labels):
    prs = Presentation()
    prs.slide_width, prs.slide_height = emu(SLIDE_W), emu(SLIDE_H)
    slide = prs.slides.add_slide(prs.slide_layouts[6])  # blank: no title, no placeholders

    for path_group, pts, arrow in paths:
        if len(pts) == 2:
            (x0, y0), (x1, y1) = pts
            shp = slide.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, emu(x0), emu(y0), emu(x1), emu(y1))
        else:
            fb = slide.shapes.build_freeform(emu(pts[0][0]), emu(pts[0][1]))
            fb.add_line_segments([(emu(x), emu(y)) for x, y in pts[1:]], close=False)
            shp = fb.convert_to_shape()
            shp.fill.background()
        strip_style(shp)
        style_line(shp, arrow)

    for b in boxes.values():
        shp = slide.shapes.add_shape(MSO[b.kind], emu(b.l), emu(b.t), emu(b.w), emu(b.h))
        strip_style(shp)
        if b.kind == "para":
            shp.adjustments[0] = PARA_ADJ
        shp.fill.solid()
        shp.fill.fore_color.rgb = FILL[b.kind]
        shp.line.color.rgb = LINE
        shp.line.width = Pt(OUTLINE_PT)
        set_text(shp.text_frame, b.text, SHAPE_PT)

    for text, x, y, w, h in labels:
        tb = slide.shapes.add_textbox(emu(x), emu(y), emu(w), emu(h))
        set_text(tb.text_frame, text, LABEL_PT)

    prs.save(OUT)


# ---------------------------------------------------------------- checks
def inside(pt, poly):
    """Strictly inside a polygon (ray casting)."""
    x, y = pt
    hit = False
    for (x1, y1), (x2, y2) in zip(poly, poly[1:] + poly[:1]):
        if (y1 > y) != (y2 > y) and x < x1 + (y - y1) * (x2 - x1) / (y2 - y1):
            hit = not hit
    return hit


def dist_to_outline(pt, poly):
    best = math.inf
    for (x1, y1), (x2, y2) in zip(poly, poly[1:] + poly[:1]):
        dx, dy = x2 - x1, y2 - y1
        t = max(0, min(1, ((pt[0] - x1) * dx + (pt[1] - y1) * dy) / (dx * dx + dy * dy)))
        best = min(best, math.hypot(pt[0] - x1 - t * dx, pt[1] - y1 - t * dy))
    return best


def samples(p0, p1, step=0.005, trim=0.0):
    n = max(2, int(math.dist(p0, p1) / step))
    for k in range(n + 1):
        t = k / n
        p = (p0[0] + t * (p1[0] - p0[0]), p0[1] + t * (p1[1] - p0[1]))
        if math.dist(p, p0) >= trim and math.dist(p, p1) >= trim:
            yield p


def seg_intersection(a, b, c, d):
    """Intersection point of segments ab and cd, or None."""
    r = (b[0] - a[0], b[1] - a[1])
    s = (d[0] - c[0], d[1] - c[1])
    den = r[0] * s[1] - r[1] * s[0]
    qp = (c[0] - a[0], c[1] - a[1])
    if abs(den) < 1e-12:  # parallel: report overlap of collinear segments
        if abs(qp[0] * r[1] - qp[1] * r[0]) > 1e-9:
            return None
        for p in (c, d):
            if min(a[0], b[0]) - 1e-9 <= p[0] <= max(a[0], b[0]) + 1e-9 and \
               min(a[1], b[1]) - 1e-9 <= p[1] <= max(a[1], b[1]) + 1e-9:
                return p
        return None
    t = (qp[0] * s[1] - qp[1] * s[0]) / den
    u = (qp[0] * r[1] - qp[1] * r[0]) / den
    if -1e-9 <= t <= 1 + 1e-9 and -1e-9 <= u <= 1 + 1e-9:
        return (a[0] + t * r[0], a[1] + t * r[1])
    return None


def check(boxes, paths, labels):
    problems = []
    segs = [(g, i, p0, p1) for i, (g, pts, _) in enumerate(paths) for p0, p1 in zip(pts, pts[1:])]
    polys = {k: b.polygon() for k, b in boxes.items()}

    # Every path starts and ends on a shape outline (join stubs end on the join line).
    for g, pts, arrow in paths:
        for end in ([pts[0], pts[-1]] if arrow else [pts[0]]):
            if min(dist_to_outline(end, p) for p in polys.values()) > 0.005:
                problems.append(f"{g}: end {end} is not on a shape outline")

    # No line runs through a shape.
    for g, _, p0, p1 in segs:
        for k, poly in polys.items():
            if any(inside(p, poly) for p in samples(p0, p1, trim=0.01)):
                problems.append(f"{g}: line crosses shape {k}")

    # No line crosses another; the join lines may only meet end to segment.
    for x in range(len(segs)):
        for y in range(x + 1, len(segs)):
            g1, i1, a, b = segs[x]
            g2, i2, c, d = segs[y]
            if i1 == i2:
                continue
            p = seg_intersection(a, b, c, d)
            if p is None:
                continue
            at_end = any(math.dist(p, q) < 1e-6 for q in (a, b, c, d))
            if not (g1 == g2 == "join" and at_end):
                problems.append(f"{g1} meets {g2} at {p}")

    # Labels: clear of every line (with room for arrowheads) and every shape.
    pad = 0.04
    for text, x, y, w, h in labels:
        rect = [(x - pad, y - pad), (x + w + pad, y - pad), (x + w + pad, y + h + pad), (x - pad, y + h + pad)]
        for g, _, p0, p1 in segs:
            if any(inside(p, rect) for p in samples(p0, p1)):
                problems.append(f"label {text!r} at ({x:.2f}, {y:.2f}) overlaps line {g}")
        grid = [(x + w * i / 20, y + h * j / 10) for i in range(21) for j in range(11)]
        for k, poly in polys.items():
            if any(inside(p, poly) for p in grid) or any(inside(p, rect) for p in poly):
                problems.append(f"label {text!r} overlaps shape {k}")

    # Shape text stays inside its shape, with a little room to spare.
    for k, b in boxes.items():
        tw, th = text_size(b.text, SHAPE_PT)
        tw, th = tw + 0.06, th + 0.02
        corners = [(b.cx + sx * tw / 2, b.cy + sy * th / 2) for sx in (-1, 1) for sy in (-1, 1)]
        if not all(inside(c, polys[k]) for c in corners):
            problems.append(f"text {b.text!r} runs out of its shape")

    # Everything on the slide.
    xs = [p[0] for _, _, a, b in segs for p in (a, b)] + [v[0] for p in polys.values() for v in p]
    ys = [p[1] for _, _, a, b in segs for p in (a, b)] + [v[1] for p in polys.values() for v in p]
    if min(xs) < 0.1 or max(xs) > SLIDE_W - 0.1 or min(ys) < 0.05 or max(ys) > SLIDE_H - 0.05:
        problems.append("drawing runs off the slide")
    return problems


def main():
    boxes, paths, labels = layout()
    build(boxes, paths, labels)
    problems = check(boxes, paths, labels)
    for p in problems:
        print("PROBLEM:", p)
    print(f"wrote {OUT}" + ("" if not problems else f" with {len(problems)} problem(s)"))
    return 1 if problems else 0


if __name__ == "__main__":
    sys.exit(main())
