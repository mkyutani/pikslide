"""Write fizzbuzz.pptx: one 16:9 slide holding a FizzBuzz flowchart and nothing else.

Run from the directory that should receive the file:

    python make_slide.py

All geometry is in inches and computed explicitly, so every arrow starts and
ends exactly on a shape outline.
"""

from lxml import etree
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_CONNECTOR, MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, MSO_AUTO_SIZE, PP_ALIGN
from pptx.oxml.ns import qn
from pptx.util import Emu, Pt

OUT = "fizzbuzz.pptx"
EMU_PER_INCH = 914400

LINE_RGB = RGBColor(0x33, 0x33, 0x33)
TEXT_RGB = RGBColor(0x1A, 0x1A, 0x1A)
FILL_RGB = {
    MSO_SHAPE.OVAL: RGBColor(0xE2, 0xEF, 0xDA),
    MSO_SHAPE.RECTANGLE: RGBColor(0xDE, 0xEB, 0xF7),
    MSO_SHAPE.DIAMOND: RGBColor(0xFF, 0xF2, 0xCC),
    MSO_SHAPE.PARALLELOGRAM: RGBColor(0xED, 0xE4, 0xF5),
}

# ---- Layout (inches; slide is 13.333 x 7.5) ---------------------------------
CX = 5.8          # centre line of the main column
PX = CX + 2.6     # centre line of the three print boxes
EX = CX + 3.2     # centre of End
BX = CX + 4.5     # vertical line down the right side that joins the prints
LX = CX - 2.7     # return loop on the left
TOP = 0.25        # top margin
GAP = 0.35        # vertical gap between stacked column shapes
PRINT_DY = 0.55   # print boxes sit below their diamond so "yes" enters them from above

OVAL = (1.6, 0.4)     # (width, height)
RECT = (2.2, 0.45)
DIAMOND = (2.4, 0.7)
PARA = (2.4, 0.45)

# key: (shape kind, text, (width, height))
SHAPES = {
    "start": (MSO_SHAPE.OVAL, "Start", OVAL),
    "init": (MSO_SHAPE.RECTANGLE, "i = 1", RECT),
    "test": (MSO_SHAPE.DIAMOND, "i <= 100", DIAMOND),
    "t15": (MSO_SHAPE.DIAMOND, "i % 15 == 0", DIAMOND),
    "t3": (MSO_SHAPE.DIAMOND, "i % 3 == 0", DIAMOND),
    "t5": (MSO_SHAPE.DIAMOND, "i % 5 == 0", DIAMOND),
    "show_i": (MSO_SHAPE.PARALLELOGRAM, "print i", PARA),
    "step": (MSO_SHAPE.RECTANGLE, "i = i + 1", RECT),
    "end": (MSO_SHAPE.OVAL, "End", OVAL),
    "p15": (MSO_SHAPE.PARALLELOGRAM, 'print "FizzBuzz"', PARA),
    "p3": (MSO_SHAPE.PARALLELOGRAM, 'print "Fizz"', PARA),
    "p5": (MSO_SHAPE.PARALLELOGRAM, 'print "Buzz"', PARA),
}
# Main column, top to bottom.
COLUMN = ["start", "init", "test", "t15", "t3", "t5", "show_i", "step"]

# ---- Geometry ---------------------------------------------------------------
geo = {}


def place(key, cx, cy):
    kind, _, (w, h) = SHAPES[key]
    # Parallelograms slant by 25% of the shorter side; their right edge is
    # inset by half that at mid-height.
    inset = 0.25 * min(w, h) if kind == MSO_SHAPE.PARALLELOGRAM else 0.0
    geo[key] = dict(cx=cx, cy=cy, w=w, h=h, inset=inset)


y = TOP
for key in COLUMN:
    h = SHAPES[key][2][1]
    place(key, CX, y + h / 2)
    y += h + GAP
place("end", EX, geo["test"]["cy"])
for key, diamond in (("p15", "t15"), ("p3", "t3"), ("p5", "t5")):
    place(key, PX, geo[diamond]["cy"] + PRINT_DY)


def top(k):
    g = geo[k]
    return (g["cx"], g["cy"] - g["h"] / 2)


def bottom(k):
    g = geo[k]
    return (g["cx"], g["cy"] + g["h"] / 2)


def left(k):
    g = geo[k]
    return (g["cx"] - g["w"] / 2, g["cy"])


def right(k):
    g = geo[k]
    return (g["cx"] + g["w"] / 2 - g["inset"] / 2, g["cy"])


# ---- Drawing helpers --------------------------------------------------------
prs = Presentation()
prs.slide_width = Emu(12192000)  # 13.333 in
prs.slide_height = Emu(6858000)  # 7.5 in
prs.core_properties.title = ""
# Blank layout: the slide gets no title placeholder.
slide = prs.slides.add_slide(prs.slide_layouts[6])
shapes = slide.shapes


def emu(inches):
    return Emu(round(inches * EMU_PER_INCH))


def strip_style(shape):
    """Remove the theme style reference so only the explicit formatting applies."""
    style = shape._element.find(qn("p:style"))
    if style is not None:
        shape._element.remove(style)


def add_node(key):
    kind, text, _ = SHAPES[key]
    g = geo[key]
    w, h = g["w"], g["h"]
    shp = shapes.add_shape(kind, emu(g["cx"] - w / 2), emu(g["cy"] - h / 2), emu(w), emu(h))
    strip_style(shp)
    shp.fill.solid()
    shp.fill.fore_color.rgb = FILL_RGB[kind]
    shp.line.color.rgb = LINE_RGB
    shp.line.width = Pt(1.25)
    tf = shp.text_frame
    tf.word_wrap = False
    tf.auto_size = MSO_AUTO_SIZE.NONE
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
    p = tf.paragraphs[0]
    p.alignment = PP_ALIGN.CENTER
    run = p.add_run()
    run.text = text
    run.font.size = Pt(14)
    run.font.color.rgb = TEXT_RGB
    return shp


def style_line(shape, arrow):
    strip_style(shape)
    shape.line.color.rgb = LINE_RGB
    shape.line.width = Pt(1.5)
    if arrow:
        tail = etree.SubElement(shape.line._get_or_add_ln(), qn("a:tailEnd"))
        tail.set("type", "triangle")
        tail.set("w", "med")
        tail.set("len", "med")


def straight(a, b, arrow=True):
    c = shapes.add_connector(MSO_CONNECTOR.STRAIGHT, emu(a[0]), emu(a[1]), emu(b[0]), emu(b[1]))
    style_line(c, arrow)
    return c


def polyline(points, arrow=True):
    builder = shapes.build_freeform(emu(points[0][0]), emu(points[0][1]), scale=1.0)
    builder.add_line_segments([(emu(x), emu(y)) for x, y in points[1:]], close=False)
    shp = builder.convert_to_shape()
    shp.fill.background()
    style_line(shp, arrow)
    return shp


def label(text, x, y, width, align):
    tb = shapes.add_textbox(emu(x), emu(y), emu(width), emu(0.25))
    tf = tb.text_frame
    tf.word_wrap = False
    tf.auto_size = MSO_AUTO_SIZE.NONE
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
    p = tf.paragraphs[0]
    p.alignment = align
    run = p.add_run()
    run.text = text
    run.font.size = Pt(12)
    run.font.color.rgb = TEXT_RGB


def label_in_gap(text, upper, lower):
    """Label beside a vertical arrow that runs from `upper` down to `lower`."""
    x = geo[upper]["cx"] + 0.1
    mid = (bottom(upper)[1] + top(lower)[1]) / 2
    label(text, x, mid - 0.125, 0.6, PP_ALIGN.LEFT)


def label_above(text, x_start, x_end, y):
    """Label centred above a horizontal arrow at height y."""
    label(text, (x_start + x_end) / 2 - 0.3, y - 0.27, 0.6, PP_ALIGN.CENTER)


# ---- Shapes -----------------------------------------------------------------
for key in SHAPES:
    add_node(key)

# ---- Arrows -----------------------------------------------------------------
# Main column, each shape into the next.
for upper, lower in zip(COLUMN, COLUMN[1:]):
    straight(bottom(upper), top(lower))

# i <= 100 "no" -> End.
straight(right("test"), left("end"))

# Each divisibility diamond's "yes": right, then down into its print box.
for p, t in (("p15", "t15"), ("p3", "t3"), ("p5", "t5")):
    polyline([right(t), (geo[p]["cx"], geo[t]["cy"]), top(p)])

# The three prints join one line down the right side into i = i + 1.
polyline([right("p15"), (BX, geo["p15"]["cy"]), (BX, geo["step"]["cy"]), right("step")])
straight(right("p3"), (BX, geo["p3"]["cy"]), arrow=False)
straight(right("p5"), (BX, geo["p5"]["cy"]), arrow=False)

# i = i + 1 round the left side back into i <= 100.
polyline([left("step"), (LX, geo["step"]["cy"]), (LX, geo["test"]["cy"]), left("test")])

# ---- Labels -----------------------------------------------------------------
label_in_gap("yes", "test", "t15")
label_in_gap("no", "t15", "t3")
label_in_gap("no", "t3", "t5")
label_in_gap("no", "t5", "show_i")

label_above("no", right("test")[0], left("end")[0], geo["test"]["cy"])
for t, p in (("t15", "p15"), ("t3", "p3"), ("t5", "p5")):
    label_above("yes", right(t)[0], geo[p]["cx"], geo[t]["cy"])

prs.save(OUT)
print("wrote", OUT)
