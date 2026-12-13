"""Write fizzbuzz.pptx: one 16:9 slide holding a FizzBuzz flowchart and nothing else.

Run from the directory that should receive the output:  python make_slide.py
"""

from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_CONNECTOR, MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.oxml.ns import qn
from pptx.util import Emu, Inches, Pt

OUT = "fizzbuzz.pptx"

# ---- slide -----------------------------------------------------------------
SLIDE_W_EMU, SLIDE_H_EMU = 12192000, 6858000  # 16:9, 13.333 x 7.5 in
SLIDE_W, SLIDE_H = SLIDE_W_EMU / 914400, SLIDE_H_EMU / 914400

# ---- style -----------------------------------------------------------------
LINE_COLOR = RGBColor(0x40, 0x40, 0x40)
TEXT_COLOR = RGBColor(0x1F, 0x1F, 0x1F)
OVAL_FILL = RGBColor(0xD9, 0xEA, 0xD3)
RECT_FILL = RGBColor(0xDC, 0xE6, 0xF2)
DIA_FILL = RGBColor(0xFF, 0xF2, 0xCC)
PARA_FILL = RGBColor(0xF2, 0xDC, 0xDB)
SHAPE_PT = 13
LABEL_PT = 12
SHAPE_LINE_PT = 1.25
ARROW_PT = 1.5

# ---- geometry (inches) -----------------------------------------------------
# The column is centred on CX. The loop on the left reaches CX-1.6 and the
# right-hand bus sits at CX+5.2, so CX is chosen to centre that span.
CX = SLIDE_W / 2 - 1.8

OVAL_W, OVAL_H = 1.4, 0.42
RECT_W, RECT_H = 1.8, 0.42
DIA_W, DIA_H = 2.4, 0.76
PARA_W, PARA_H = 2.6, 0.42
PARA_ADJ = 0.25  # slant = PARA_ADJ * min(w, h); python-pptx adjustment value

GAP = 0.28  # vertical gap between stacked shapes (room for arrow + label)
PARA_SLANT = PARA_ADJ * min(PARA_W, PARA_H)

# Column, top to bottom: Start, i = 1, i <= 100, i % 15, i % 3, i % 5, print i, i = i + 1
COLUMN = [OVAL_H, RECT_H, DIA_H, DIA_H, DIA_H, DIA_H, PARA_H, RECT_H]

RIGHT_X = CX + DIA_W / 2 + 0.7  # left edge of the right-hand prints and End
BUS_X = RIGHT_X + PARA_W + 0.7  # vertical line down the right side
LOOP_X = CX - DIA_W / 2 - 0.4  # vertical line down the left side


def stack(heights, top, gap):
    """Return the top coordinate of each shape when stacked with a fixed gap."""
    tops, y = [], top
    for h in heights:
        tops.append(y)
        y += h + gap
    return tops


total = sum(COLUMN) + GAP * (len(COLUMN) - 1)
TOP0 = (SLIDE_H - total) / 2
TOPS = stack(COLUMN, TOP0, GAP)


class Node:
    """A placed shape plus the points where connectors meet its outline."""

    def __init__(self, shape, l, t, w, h, slant=0.0):
        self.shape = shape
        self.l, self.t, self.w, self.h = l, t, w, h
        self.r, self.b = l + w, t + h
        self.cx, self.cy = l + w / 2, t + h / 2
        self.slant = slant

    @property
    def top(self):
        return (self.cx, self.t)

    @property
    def bottom(self):
        return (self.cx, self.b)

    @property
    def left(self):
        # Parallelogram sides slope; at mid-height the left side is slant/2 in.
        return (self.l + self.slant / 2, self.cy)

    @property
    def right(self):
        return (self.r - self.slant / 2, self.cy)


def add_node(kind, text, l, t, w, h, fill, name=None):
    shape = slide.shapes.add_shape(kind, Inches(l), Inches(t), Inches(w), Inches(h))
    shape.name = name or text
    if kind == MSO_SHAPE.PARALLELOGRAM:
        shape.adjustments[0] = PARA_ADJ
    shape.fill.solid()
    shape.fill.fore_color.rgb = fill
    shape.line.color.rgb = LINE_COLOR
    shape.line.width = Pt(SHAPE_LINE_PT)
    shape.shadow.inherit = False

    tf = shape.text_frame
    tf.margin_left = tf.margin_right = Inches(0.02)
    tf.margin_top = tf.margin_bottom = Inches(0.01)
    tf.word_wrap = False
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    para = tf.paragraphs[0]
    para.alignment = PP_ALIGN.CENTER
    run = para.add_run()
    run.text = text
    run.font.size = Pt(SHAPE_PT)
    run.font.color.rgb = TEXT_COLOR

    slant = PARA_SLANT if kind == MSO_SHAPE.PARALLELOGRAM else 0.0
    return Node(shape, l, t, w, h, slant)


def add_line(p1, p2, arrow=False):
    conn = slide.shapes.add_connector(
        MSO_CONNECTOR.STRAIGHT,
        Inches(p1[0]), Inches(p1[1]), Inches(p2[0]), Inches(p2[1]),
    )
    conn.line.color.rgb = LINE_COLOR
    conn.line.width = Pt(ARROW_PT)
    ln = conn.line._get_or_add_ln()
    ln.set("cap", "rnd")
    if arrow:
        tail = ln.makeelement(qn("a:tailEnd"), {"type": "triangle", "w": "med", "len": "med"})
        ln.append(tail)
    # The connector style points at a theme effect that adds a shadow; turn it off.
    ln.addnext(ln.makeelement(qn("a:effectLst"), {}))
    return conn


def add_label(text, l, t, w=0.5, h=0.22):
    box = slide.shapes.add_textbox(Inches(l), Inches(t), Inches(w), Inches(h))
    tf = box.text_frame
    tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
    tf.word_wrap = False
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    para = tf.paragraphs[0]
    para.alignment = PP_ALIGN.LEFT
    run = para.add_run()
    run.text = text
    run.font.size = Pt(LABEL_PT)
    run.font.color.rgb = TEXT_COLOR
    return box


def label_below_arrow_vertical(text, upper, lower):
    """Label a vertical arrow between two nodes, placed just right of the line."""
    mid = (upper.b + lower.t) / 2
    add_label(text, CX + 0.08, mid - 0.11)


def label_above_arrow_horizontal(text, node):
    """Label a horizontal arrow leaving node's right vertex, placed above the line."""
    add_label(text, node.r + 0.05, node.cy - 0.27)


# ---- build -----------------------------------------------------------------
prs = Presentation()
prs.slide_width = Emu(SLIDE_W_EMU)
prs.slide_height = Emu(SLIDE_H_EMU)
slide = prs.slides.add_slide(prs.slide_layouts[6])  # Blank: no placeholders

OVAL, RECT, DIA, PARA = (
    MSO_SHAPE.OVAL, MSO_SHAPE.RECTANGLE, MSO_SHAPE.DIAMOND, MSO_SHAPE.PARALLELOGRAM,
)

start = add_node(OVAL, "Start", CX - OVAL_W / 2, TOPS[0], OVAL_W, OVAL_H, OVAL_FILL)
init = add_node(RECT, "i = 1", CX - RECT_W / 2, TOPS[1], RECT_W, RECT_H, RECT_FILL)
cond = add_node(DIA, "i <= 100", CX - DIA_W / 2, TOPS[2], DIA_W, DIA_H, DIA_FILL)
d15 = add_node(DIA, "i % 15 == 0", CX - DIA_W / 2, TOPS[3], DIA_W, DIA_H, DIA_FILL)
d3 = add_node(DIA, "i % 3 == 0", CX - DIA_W / 2, TOPS[4], DIA_W, DIA_H, DIA_FILL)
d5 = add_node(DIA, "i % 5 == 0", CX - DIA_W / 2, TOPS[5], DIA_W, DIA_H, DIA_FILL)
pi = add_node(PARA, "print i", CX - PARA_W / 2, TOPS[6], PARA_W, PARA_H, PARA_FILL)
inc = add_node(RECT, "i = i + 1", CX - RECT_W / 2, TOPS[7], RECT_W, RECT_H, RECT_FILL)

end = add_node(OVAL, "End", RIGHT_X, cond.cy - OVAL_H / 2, OVAL_W, OVAL_H, OVAL_FILL)
pf = add_node(PARA, 'print "FizzBuzz"', RIGHT_X, d15.cy - PARA_H / 2, PARA_W, PARA_H, PARA_FILL)
pz = add_node(PARA, 'print "Fizz"', RIGHT_X, d3.cy - PARA_H / 2, PARA_W, PARA_H, PARA_FILL)
pb = add_node(PARA, 'print "Buzz"', RIGHT_X, d5.cy - PARA_H / 2, PARA_W, PARA_H, PARA_FILL)

# Main column
add_line(start.bottom, init.top, arrow=True)
add_line(init.bottom, cond.top, arrow=True)
add_line(cond.bottom, d15.top, arrow=True)
label_below_arrow_vertical("yes", cond, d15)
add_line(d15.bottom, d3.top, arrow=True)
label_below_arrow_vertical("no", d15, d3)
add_line(d3.bottom, d5.top, arrow=True)
label_below_arrow_vertical("no", d3, d5)
add_line(d5.bottom, pi.top, arrow=True)
label_below_arrow_vertical("no", d5, pi)
add_line(pi.bottom, inc.top, arrow=True)

# End, to the right of the loop test
add_line(cond.right, end.left, arrow=True)
label_above_arrow_horizontal("no", cond)

# Three "yes" branches to their prints
for diamond, node in ((d15, pf), (d3, pz), (d5, pb)):
    add_line(diamond.right, node.left, arrow=True)
    label_above_arrow_horizontal("yes", diamond)

# The three prints join one bus down the right side into i = i + 1
for node in (pf, pz, pb):
    add_line(node.right, (BUS_X, node.cy))
add_line((BUS_X, pf.cy), (BUS_X, inc.cy))
add_line((BUS_X, inc.cy), inc.right, arrow=True)

# Loop from i = i + 1 round the left side back into i <= 100
add_line(inc.left, (LOOP_X, inc.cy))
add_line((LOOP_X, inc.cy), (LOOP_X, cond.cy))
add_line((LOOP_X, cond.cy), cond.left, arrow=True)

prs.save(OUT)
print(f"wrote {OUT}")
