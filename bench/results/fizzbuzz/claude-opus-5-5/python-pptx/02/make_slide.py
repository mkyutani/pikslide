"""Write fizzbuzz.pptx: a single slide holding a FizzBuzz flowchart."""

from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_CONNECTOR, MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, MSO_AUTO_SIZE, PP_ALIGN
from pptx.oxml.ns import qn
from pptx.util import Emu, Inches, Pt
from lxml import etree

SLIDE_W, SLIDE_H = 13.333, 7.5

LINE_COLOR = RGBColor(0x26, 0x32, 0x38)
TEXT_COLOR = RGBColor(0x11, 0x11, 0x11)
LINE_W = Pt(1.5)
FONT = "Calibri"
SHAPE_PT = 14
LABEL_PT = 12

FILLS = {
    "oval": RGBColor(0xC8, 0xE6, 0xC9),
    "rect": RGBColor(0xBB, 0xDE, 0xFB),
    "diamond": RGBColor(0xFF, 0xEC, 0xB3),
    "para": RGBColor(0xF8, 0xBB, 0xD0),
}
GEOMETRY = {
    "oval": MSO_SHAPE.OVAL,
    "rect": MSO_SHAPE.RECTANGLE,
    "diamond": MSO_SHAPE.DIAMOND,
    "para": MSO_SHAPE.PARALLELOGRAM,
}

# ---------------------------------------------------------------- geometry
OVAL_W, OVAL_H = 1.4, 0.45
RECT_W, RECT_H = 1.6, 0.45
DIA_W, DIA_H = 2.2, 0.7
PARA_H = 0.45
PRINT_I_W = 1.6
PRINT_W = 2.2          # width of the three prints on the right
GAP = 0.32             # vertical gap between column shapes
SIDE_GAP = 0.95        # diamond vertex -> print on the right
BUS_GAP = 0.4          # print right edge -> joining line
LOOP_GAP = 0.45        # diamond left vertex -> loop-back line

# Parallelogram slant (preset geometry, adj = 25000): the top edge starts
# ss * 0.25 in from the left, so the slanted side is at x = slant / 2 halfway
# down.
SLANT = min(PRINT_W, PARA_H) * 0.25

column = [
    ("start", "oval", "Start", OVAL_W, OVAL_H),
    ("init", "rect", "i = 1", RECT_W, RECT_H),
    ("loop", "diamond", "i <= 100", DIA_W, DIA_H),
    ("m15", "diamond", "i % 15 == 0", DIA_W, DIA_H),
    ("m3", "diamond", "i % 3 == 0", DIA_W, DIA_H),
    ("m5", "diamond", "i % 5 == 0", DIA_W, DIA_H),
    ("print_i", "para", "print i", PRINT_I_W, PARA_H),
    ("inc", "rect", "i = i + 1", RECT_W, RECT_H),
]

# Horizontal placement, centred on the slide between the loop line on the
# left and the joining line on the right.
left_extent = DIA_W / 2 + LOOP_GAP
right_extent = DIA_W / 2 + SIDE_GAP + PRINT_W + BUS_GAP
CX = SLIDE_W / 2 - (right_extent - left_extent) / 2
LOOP_X = CX - left_extent
PRINT_L = CX + DIA_W / 2 + SIDE_GAP
PRINT_CX = PRINT_L + PRINT_W / 2
BUS_X = CX + right_extent

# Vertical placement, centred on the slide.
total_h = sum(c[4] for c in column) + GAP * (len(column) - 1)
y = (SLIDE_H - total_h) / 2

box = {}  # name -> (left, top, width, height) in inches
for name, kind, text, w, h in column:
    box[name] = (CX - w / 2, y, w, h)
    y += h + GAP

def cy(name):
    l, t, w, h = box[name]
    return t + h / 2

def top(name):
    return box[name][1]

def bottom(name):
    l, t, w, h = box[name]
    return t + h

def left(name):
    return box[name][0]

def right(name):
    l, t, w, h = box[name]
    return l + w

side = [
    ("end", "oval", "End", "loop", OVAL_W, OVAL_H),
    ("p15", "para", 'print "FizzBuzz"', "m15", PRINT_W, PARA_H),
    ("p3", "para", 'print "Fizz"', "m3", PRINT_W, PARA_H),
    ("p5", "para", 'print "Buzz"', "m5", PRINT_W, PARA_H),
]
for name, kind, text, row, w, h in side:
    box[name] = (PRINT_CX - w / 2, cy(row) - h / 2, w, h)

# ------------------------------------------------------------------ helpers
prs = Presentation()
prs.slide_width = Inches(SLIDE_W)
prs.slide_height = Inches(SLIDE_H)
slide = prs.slides.add_slide(prs.slide_layouts[6])  # blank layout
for ph in list(slide.placeholders):
    ph._element.getparent().remove(ph._element)

def emu(v):
    return Emu(int(round(Inches(v))))

def drop_style(shape):
    """Remove the theme style reference so no theme effects (shadows) apply."""
    style = shape._element.find(qn("p:style"))
    if style is not None:
        shape._element.remove(style)

def style_line(shape, arrow):
    shape.line.color.rgb = LINE_COLOR
    shape.line.width = LINE_W
    ln = shape.line._get_or_add_ln()
    etree.SubElement(ln, qn("a:miter"), lim="800000")
    if arrow:
        etree.SubElement(ln, qn("a:tailEnd"), type="triangle", w="med", len="med")

def set_text(tf, text, size, align, anchor):
    tf.word_wrap = False
    tf.auto_size = MSO_AUTO_SIZE.NONE
    tf.margin_left = tf.margin_right = 0
    tf.margin_top = tf.margin_bottom = 0
    tf.vertical_anchor = anchor
    p = tf.paragraphs[0]
    p.alignment = align
    run = p.add_run()
    run.text = text
    run.font.size = Pt(size)
    run.font.name = FONT
    run.font.color.rgb = TEXT_COLOR

def add_node(name, kind, text):
    l, t, w, h = box[name]
    shp = slide.shapes.add_shape(GEOMETRY[kind], emu(l), emu(t), emu(w), emu(h))
    drop_style(shp)
    shp.fill.solid()
    shp.fill.fore_color.rgb = FILLS[kind]
    shp.line.color.rgb = LINE_COLOR
    shp.line.width = LINE_W
    shp.name = name
    set_text(shp.text_frame, text, SHAPE_PT, PP_ALIGN.CENTER, MSO_ANCHOR.MIDDLE)
    return shp

def add_path(points, arrow=True):
    """A polyline through points (inches); arrowhead at the last point."""
    if len(points) == 2:
        (x1, y1), (x2, y2) = points
        shp = slide.shapes.add_connector(
            MSO_CONNECTOR.STRAIGHT, emu(x1), emu(y1), emu(x2), emu(y2))
    else:
        fb = slide.shapes.build_freeform(emu(points[0][0]), emu(points[0][1]))
        fb.add_line_segments([(emu(x), emu(y)) for x, y in points[1:]],
                             close=False)
        shp = fb.convert_to_shape()
        shp.fill.background()
    drop_style(shp)
    style_line(shp, arrow)
    return shp

LABEL_W, LABEL_H = 0.4, 0.22
LABEL_PAD = 0.07

def label_right_of_vertical(text, x, y_top, y_bottom):
    """Label just right of a vertical line, centred in its span."""
    t = (y_top + y_bottom) / 2 - LABEL_H / 2
    tb = slide.shapes.add_textbox(emu(x + LABEL_PAD), emu(t),
                                  emu(LABEL_W), emu(LABEL_H))
    set_text(tb.text_frame, text, LABEL_PT, PP_ALIGN.LEFT, MSO_ANCHOR.MIDDLE)

def label_above_horizontal(text, x_left, x_right, y):
    """Label just above a horizontal line, centred along it."""
    l = (x_left + x_right) / 2 - LABEL_W / 2
    tb = slide.shapes.add_textbox(emu(l), emu(y - LABEL_PAD / 2 - LABEL_H),
                                  emu(LABEL_W), emu(LABEL_H))
    set_text(tb.text_frame, text, LABEL_PT, PP_ALIGN.CENTER, MSO_ANCHOR.BOTTOM)

# -------------------------------------------------------------------- shapes
for name, kind, text, *_ in column:
    add_node(name, kind, text)
for name, kind, text, *_ in side:
    add_node(name, kind, text)

# -------------------------------------------------------------------- arrows
# Down the column.
names = [c[0] for c in column]
for a, b in zip(names, names[1:]):
    add_path([(CX, bottom(a)), (CX, top(b))])
    if a == "loop":
        label_right_of_vertical("yes", CX, bottom(a), top(b))
    elif a in ("m15", "m3", "m5"):
        label_right_of_vertical("no", CX, bottom(a), top(b))

# i <= 100 --no--> End.
y_loop = cy("loop")
add_path([(right("loop"), y_loop), (left("end"), y_loop)])
label_above_horizontal("no", right("loop"), left("end"), y_loop)

# Each divisibility test --yes--> its print (ending on the slanted side).
for d, p in (("m15", "p15"), ("m3", "p3"), ("m5", "p5")):
    yy = cy(d)
    x_end = left(p) + SLANT / 2
    add_path([(right(d), yy), (x_end, yy)])
    label_above_horizontal("yes", right(d), x_end, yy)

# The prints join one line down the right side into i = i + 1.
y_inc = cy("inc")
add_path([(right("p15") - SLANT / 2, cy("p15")), (BUS_X, cy("p15")),
          (BUS_X, y_inc), (right("inc"), y_inc)])
for p in ("p3", "p5"):
    add_path([(right(p) - SLANT / 2, cy(p)), (BUS_X, cy(p))], arrow=False)

# i = i + 1 round the left side back into i <= 100.
add_path([(left("inc"), y_inc), (LOOP_X, y_inc),
          (LOOP_X, y_loop), (left("loop"), y_loop)])

prs.save("fizzbuzz.pptx")
print("wrote fizzbuzz.pptx")
