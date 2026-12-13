"""Build fizzbuzz.pptx: a single slide holding a FizzBuzz flowchart."""

from lxml import etree
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_CONNECTOR, MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, MSO_AUTO_SIZE, PP_ALIGN
from pptx.oxml.ns import qn
from pptx.util import Emu, Inches, Pt

# ---------------------------------------------------------------- styling
OUTLINE = RGBColor(0x1F, 0x3A, 0x5F)
LINE = RGBColor(0x33, 0x33, 0x33)
TEXT = RGBColor(0x1A, 0x1A, 0x1A)
LABEL = RGBColor(0x55, 0x55, 0x55)
FILL_TERM = RGBColor(0xD9, 0xEA, 0xD3)   # ovals
FILL_PROC = RGBColor(0xDA, 0xE8, 0xFC)   # rectangles
FILL_DEC = RGBColor(0xFF, 0xF2, 0xCC)    # diamonds
FILL_IO = RGBColor(0xF8, 0xDE, 0xE0)     # parallelograms
FONT = "Calibri"
SHAPE_PT = 16
LABEL_PT = 12

# ---------------------------------------------------------------- geometry (inches)
SLIDE_W, SLIDE_H = 13.333, 7.5

OVAL_W, OVAL_H = 1.6, 0.5
RECT_W, RECT_H = 1.8, 0.5
DIA_W, DIA_H = 2.6, 0.72
PARA_W, PARA_H = 2.4, 0.5
PARA_ADJ = 0.25                           # preset default adj (25000)
PARA_INSET = PARA_ADJ * min(PARA_W, PARA_H) / 2   # slanted side at mid-height

GAP = 0.3                                 # vertical gap between column shapes
DIA_TO_PRINT = 1.1                        # horizontal gap diamond -> print
BUS_OUT = 0.5                             # how far the side lines sit outside

# Main column, top to bottom.
column = [
    ("start", MSO_SHAPE.OVAL, OVAL_W, OVAL_H, "Start", FILL_TERM),
    ("init", MSO_SHAPE.RECTANGLE, RECT_W, RECT_H, "i = 1", FILL_PROC),
    ("cond", MSO_SHAPE.DIAMOND, DIA_W, DIA_H, "i <= 100", FILL_DEC),
    ("m15", MSO_SHAPE.DIAMOND, DIA_W, DIA_H, "i % 15 == 0", FILL_DEC),
    ("m3", MSO_SHAPE.DIAMOND, DIA_W, DIA_H, "i % 3 == 0", FILL_DEC),
    ("m5", MSO_SHAPE.DIAMOND, DIA_W, DIA_H, "i % 5 == 0", FILL_DEC),
    ("pi", MSO_SHAPE.PARALLELOGRAM, PARA_W, PARA_H, "print i", FILL_IO),
    ("inc", MSO_SHAPE.RECTANGLE, RECT_W, RECT_H, "i = i + 1", FILL_PROC),
]

# Horizontal placement: centre the whole drawing (left loop line .. right bus).
left_extent = DIA_W / 2 + BUS_OUT
right_extent = DIA_W / 2 + DIA_TO_PRINT + PARA_W + BUS_OUT
CX = SLIDE_W / 2 - (right_extent - left_extent) / 2   # column centre x
PX = CX + DIA_W / 2 + DIA_TO_PRINT + PARA_W / 2        # print / End centre x
X_LEFT = CX - left_extent                              # loop-back line x
X_RIGHT = CX + right_extent                            # merge line x

# Vertical placement: centre the column.
total_h = sum(c[3] for c in column) + GAP * (len(column) - 1)
y = (SLIDE_H - total_h) / 2
geo = {}            # name -> (cx, cy, w, h)
for name, _kind, w, h, _text, _fill in column:
    geo[name] = (CX, y + h / 2, w, h)
    y += h + GAP


def top(n):
    cx, cy, w, h = geo[n]
    return cx, cy - h / 2


def bottom(n):
    cx, cy, w, h = geo[n]
    return cx, cy + h / 2


def left(n):
    cx, cy, w, h = geo[n]
    return cx - w / 2, cy


def right(n):
    cx, cy, w, h = geo[n]
    return cx + w / 2, cy


# ---------------------------------------------------------------- pptx helpers
prs = Presentation()
prs.slide_width = Emu(12192000)
prs.slide_height = Emu(6858000)
slide = prs.slides.add_slide(prs.slide_layouts[6])      # "Blank": no placeholders
for ph in list(slide.placeholders):                     # belt and braces
    ph._element.getparent().remove(ph._element)


def style_text(tf, text, size, color, align=PP_ALIGN.CENTER, margin=0.04):
    tf.word_wrap = False
    tf.auto_size = MSO_AUTO_SIZE.NONE
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    tf.margin_left = tf.margin_right = Inches(margin)
    tf.margin_top = tf.margin_bottom = Inches(0)
    p = tf.paragraphs[0]
    p.alignment = align
    run = p.add_run()
    run.text = text
    run.font.size = Pt(size)
    run.font.name = FONT
    run.font.color.rgb = color


def add_box(name, kind, text, fill):
    cx, cy, w, h = geo[name]
    shp = slide.shapes.add_shape(
        kind, Inches(cx - w / 2), Inches(cy - h / 2), Inches(w), Inches(h))
    shp.fill.solid()
    shp.fill.fore_color.rgb = fill
    shp.line.color.rgb = OUTLINE
    shp.line.width = Pt(1.5)
    shp.shadow.inherit = False
    if kind == MSO_SHAPE.PARALLELOGRAM:
        shp.adjustments[0] = PARA_ADJ
    style_text(shp.text_frame, text, SHAPE_PT, TEXT)
    return shp


def segment(p1, p2, head=False):
    c = slide.shapes.add_connector(
        MSO_CONNECTOR.STRAIGHT,
        Inches(p1[0]), Inches(p1[1]), Inches(p2[0]), Inches(p2[1]))
    c.line.color.rgb = LINE
    c.line.width = Pt(1.5)
    c.shadow.inherit = False                 # drop the theme's soft shadow
    ln = c.line._get_or_add_ln()
    ln.set("cap", "rnd")                     # smooth corners where segments meet
    if head:
        tail = etree.SubElement(ln, qn("a:tailEnd"))
        tail.set("type", "triangle")
        tail.set("w", "med")
        tail.set("len", "med")
    return c


def path(*points):
    """Polyline through points; arrowhead on the last point."""
    for i in range(len(points) - 1):
        segment(points[i], points[i + 1], head=(i == len(points) - 2))


def label(text, x, y, w=0.45, h=0.24, align=PP_ALIGN.LEFT):
    tb = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    style_text(tb.text_frame, text, LABEL_PT, LABEL, align=align, margin=0)
    return tb


def label_below(text, pt):
    """Label just right of a downward arrow leaving pt."""
    label(text, pt[0] + 0.09, pt[1] + (GAP - 0.24) / 2)


def label_right(text, pt):
    """Label just above a rightward arrow leaving pt."""
    label(text, pt[0] + 0.12, pt[1] - 0.04 - 0.24)


# ---------------------------------------------------------------- shapes
for name, kind, _w, _h, text, fill in column:
    add_box(name, kind, text, fill)

side = {                         # diamond -> (print name, text)
    "m15": ("pfb", 'print "FizzBuzz"'),
    "m3": ("pf", 'print "Fizz"'),
    "m5": ("pb", 'print "Buzz"'),
}
for dia, (pname, text) in side.items():
    geo[pname] = (PX, geo[dia][1], PARA_W, PARA_H)
    add_box(pname, MSO_SHAPE.PARALLELOGRAM, text, FILL_IO)

geo["end"] = (PX, geo["cond"][1], OVAL_W, OVAL_H)
add_box("end", MSO_SHAPE.OVAL, "End", FILL_TERM)

# ---------------------------------------------------------------- arrows
names = [c[0] for c in column]
for a, b in zip(names, names[1:]):
    path(bottom(a), top(b))
    if a == "cond":
        label_below("yes", bottom(a))
    elif a in side:
        label_below("no", bottom(a))

# i <= 100 --no--> End
path(right("cond"), left("end"))
label_right("no", right("cond"))

# Each modulo test --yes--> its print (ending on the slanted left side).
for dia, (pname, _text) in side.items():
    x_edge = PX - PARA_W / 2 + PARA_INSET
    path(right(dia), (x_edge, geo[pname][1]))
    label_right("yes", right(dia))

# Prints merge into one line down the right side, then into i = i + 1.
y_fb, y_f, y_b = geo["pfb"][1], geo["pf"][1], geo["pb"][1]
x_out = PX + PARA_W / 2 - PARA_INSET          # slanted right side at mid-height
y_inc = geo["inc"][1]
segment((x_out, y_fb), (X_RIGHT, y_fb))
segment((x_out, y_f), (X_RIGHT, y_f))
segment((x_out, y_b), (X_RIGHT, y_b))
path((X_RIGHT, y_fb), (X_RIGHT, y_inc), right("inc"))

# i = i + 1 loops round the left side back into i <= 100.
path(left("inc"), (X_LEFT, y_inc), (X_LEFT, geo["cond"][1]), left("cond"))

prs.save("fizzbuzz.pptx")
print("wrote fizzbuzz.pptx")
