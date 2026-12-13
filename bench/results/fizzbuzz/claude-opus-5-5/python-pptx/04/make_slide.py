"""Write fizzbuzz.pptx: a single slide holding a FizzBuzz flowchart."""

from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_CONNECTOR, MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, MSO_AUTO_SIZE, PP_ALIGN
from pptx.oxml.ns import qn
from pptx.util import Emu, Inches, Pt

SLIDE_W, SLIDE_H = 13.333, 7.5

CODE_FONT = "Consolas"
LABEL_FONT = "Calibri"
LINE_COLOR = RGBColor(0x26, 0x32, 0x38)
TEXT_COLOR = RGBColor(0x1A, 0x1A, 0x1A)
LINE_W = Pt(1.5)

FILLS = {
    "oval": RGBColor(0xD5, 0xEE, 0xD8),
    "rect": RGBColor(0xD6, 0xE6, 0xF5),
    "diamond": RGBColor(0xFF, 0xF1, 0xC6),
    "para": RGBColor(0xE8, 0xDD, 0xF3),
}
MSO = {
    "oval": MSO_SHAPE.OVAL,
    "rect": MSO_SHAPE.RECTANGLE,
    "diamond": MSO_SHAPE.DIAMOND,
    "para": MSO_SHAPE.PARALLELOGRAM,
}
PARA_ADJ = 0.25  # parallelogram slant as a fraction of min(w, h)

# ---------------------------------------------------------------- geometry
# All geometry is in inches; shapes are described by centre, width, height.

SIZES = {  # kind -> (width, height)
    "oval": (1.5, 0.5),
    "rect": (1.7, 0.48),
    "diamond": (2.6, 0.74),
    "para": (3.0, 0.48),
}

COLUMN = [  # (key, kind, text)
    ("start", "oval", "Start"),
    ("init", "rect", "i = 1"),
    ("cond", "diamond", "i <= 100"),
    ("m15", "diamond", "i % 15 == 0"),
    ("m3", "diamond", "i % 3 == 0"),
    ("m5", "diamond", "i % 5 == 0"),
    ("pi", "para", "print i"),
    ("inc", "rect", "i = i + 1"),
]

MARGIN_Y = 0.16
total_h = sum(SIZES[k][1] for _, k, _ in COLUMN)
GAP = (SLIDE_H - 2 * MARGIN_Y - total_h) / (len(COLUMN) - 1)

# Horizontal plan (before centring on the slide):
LOOP_X = 0.0                    # x of the loop-back line on the left
COL_X = LOOP_X + 0.65 + SIZES["diamond"][0] / 2   # column centre
YES_LEN = 1.15                  # length of the "yes" arrows to the prints
para_w, para_h = SIZES["para"]
para_slant = PARA_ADJ * min(para_w, para_h)
# left outline of a print at mid-height sits half a slant in from its box
PRINT_CX = COL_X + SIZES["diamond"][0] / 2 + YES_LEN - para_slant / 2 + para_w / 2
TRUNK_X = PRINT_CX + para_w / 2 + 0.55   # the joined line down the right side

# centre the drawing horizontally on the slide
shift = (SLIDE_W - (TRUNK_X - LOOP_X)) / 2 - LOOP_X
LOOP_X += shift
COL_X += shift
PRINT_CX += shift
TRUNK_X += shift

shapes_geo = {}  # key -> dict(kind, text, cx, cy, w, h)
y = MARGIN_Y
for key, kind, text in COLUMN:
    w, h = SIZES[kind]
    shapes_geo[key] = dict(kind=kind, text=text, cx=COL_X, cy=y + h / 2, w=w, h=h)
    y += h + GAP

for key, row, text in [
    ("pfb", "m15", 'print "FizzBuzz"'),
    ("pf", "m3", 'print "Fizz"'),
    ("pb", "m5", 'print "Buzz"'),
]:
    w, h = SIZES["para"]
    shapes_geo[key] = dict(kind="para", text=text, cx=PRINT_CX,
                           cy=shapes_geo[row]["cy"], w=w, h=h)

w, h = SIZES["oval"]
shapes_geo["end"] = dict(kind="oval", text="End", cx=PRINT_CX,
                         cy=shapes_geo["cond"]["cy"], w=w, h=h)


def top(k):
    g = shapes_geo[k]
    return (g["cx"], g["cy"] - g["h"] / 2)


def bottom(k):
    g = shapes_geo[k]
    return (g["cx"], g["cy"] + g["h"] / 2)


def left(k):
    """Point on the outline at mid-height on the left."""
    g = shapes_geo[k]
    x = g["cx"] - g["w"] / 2
    if g["kind"] == "para":  # slanted side: mid-height is half a slant in
        x += PARA_ADJ * min(g["w"], g["h"]) / 2
    return (x, g["cy"])


def right(k):
    g = shapes_geo[k]
    x = g["cx"] + g["w"] / 2
    if g["kind"] == "para":
        x -= PARA_ADJ * min(g["w"], g["h"]) / 2
    return (x, g["cy"])


# ---------------------------------------------------------------- drawing
prs = Presentation()
prs.slide_width = Inches(SLIDE_W)
prs.slide_height = Inches(SLIDE_H)
slide = prs.slides.add_slide(prs.slide_layouts[6])  # blank: no placeholders
for ph in list(slide.placeholders):
    ph._element.getparent().remove(ph._element)


def emu(v):
    return Emu(int(round(Inches(v))))


def style_run(run, font, size, italic=False):
    run.font.name = font
    run.font.size = Pt(size)
    run.font.italic = italic
    run.font.color.rgb = TEXT_COLOR
    rpr = run._r.get_or_add_rPr()
    for tag in ("a:latin", "a:ea", "a:cs"):
        el = rpr.find(qn(tag))
        if el is None:
            el = rpr.makeelement(qn(tag), {})
            rpr.append(el)
        el.set("typeface", font)


def set_text(shape, text, font, size, italic=False):
    tf = shape.text_frame
    tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
    tf.word_wrap = False
    tf.auto_size = MSO_AUTO_SIZE.NONE
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    p = tf.paragraphs[0]
    p.alignment = PP_ALIGN.CENTER
    run = p.add_run()
    run.text = text
    style_run(run, font, size, italic)


def add_arrowhead(line_format):
    ln = line_format._get_or_add_ln()
    tail = ln.makeelement(qn("a:tailEnd"), {"type": "triangle", "w": "med", "len": "med"})
    ln.append(tail)


def style_line(line_format):
    line_format.color.rgb = LINE_COLOR
    line_format.width = LINE_W


for key, g in shapes_geo.items():
    shp = slide.shapes.add_shape(
        MSO[g["kind"]],
        emu(g["cx"] - g["w"] / 2), emu(g["cy"] - g["h"] / 2), emu(g["w"]), emu(g["h"]),
    )
    shp.name = key
    if g["kind"] == "para":
        shp.adjustments[0] = PARA_ADJ
    shp.shadow.inherit = False
    shp.fill.solid()
    shp.fill.fore_color.rgb = FILLS[g["kind"]]
    style_line(shp.line)
    set_text(shp, g["text"], CODE_FONT, 15)


def segment(p1, p2, arrow=True):
    c = slide.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, emu(p1[0]), emu(p1[1]),
                                   emu(p2[0]), emu(p2[1]))
    c.shadow.inherit = False  # no theme drop shadow under the line
    style_line(c.line)
    if arrow:
        add_arrowhead(c.line)
    return c


def polyline(points, arrow=True):
    fb = slide.shapes.build_freeform(emu(points[0][0]), emu(points[0][1]), scale=1.0)
    fb.add_line_segments([(emu(x), emu(y)) for x, y in points[1:]], close=False)
    shp = fb.convert_to_shape()
    shp.fill.background()
    shp.shadow.inherit = False
    style_line(shp.line)
    if arrow:
        add_arrowhead(shp.line)
    return shp


LABEL_W, LABEL_H = 0.5, 0.26


def label(text, x, y):
    """Label box with its centre at (x, y)."""
    tb = slide.shapes.add_textbox(emu(x - LABEL_W / 2), emu(y - LABEL_H / 2),
                                  emu(LABEL_W), emu(LABEL_H))
    set_text(tb, text, LABEL_FONT, 13, italic=True)


def label_right_of_vertical(text, p1, p2):
    """Label beside a downward arrow, just to the right of the line."""
    label(text, p1[0] + 0.07 + LABEL_W / 2 - 0.1, (p1[1] + p2[1]) / 2)


def label_above_horizontal(text, p1, p2):
    label(text, (p1[0] + p2[0]) / 2, p1[1] - 0.04 - LABEL_H / 2)


# main column
order = [k for k, _, _ in COLUMN]
labels_down = {"cond": "yes", "m15": "no", "m3": "no", "m5": "no"}
for a, b in zip(order, order[1:]):
    p1, p2 = bottom(a), top(b)
    segment(p1, p2)
    if a in labels_down:
        label_right_of_vertical(labels_down[a], p1, p2)

# i <= 100 --no--> End
p1, p2 = right("cond"), left("end")
segment(p1, p2)
label_above_horizontal("no", p1, p2)

# diamonds --yes--> prints
for d, p in [("m15", "pfb"), ("m3", "pf"), ("m5", "pb")]:
    p1, p2 = right(d), left(p)
    segment(p1, p2)
    label_above_horizontal("yes", p1, p2)

# prints join into one line down the right side, into i = i + 1
inc_r = right("inc")
polyline([right("pfb"), (TRUNK_X, right("pfb")[1]), (TRUNK_X, inc_r[1]), inc_r])
for p in ("pf", "pb"):
    segment(right(p), (TRUNK_X, right(p)[1]), arrow=False)

# i = i + 1 back round the left side into i <= 100
inc_l, cond_l = left("inc"), left("cond")
polyline([inc_l, (LOOP_X, inc_l[1]), (LOOP_X, cond_l[1]), cond_l])

prs.save("fizzbuzz.pptx")
print("wrote fizzbuzz.pptx")
