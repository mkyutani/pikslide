"""Write fizzbuzz.pptx: one slide holding a FizzBuzz flowchart and nothing else.

Run from the directory that should receive the file:  python make_slide.py
"""

from lxml import etree
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_CONNECTOR, MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, MSO_AUTO_SIZE, PP_ALIGN
from pptx.oxml.ns import qn
from pptx.util import Emu, Inches, Pt

OUT = "fizzbuzz.pptx"

# 16:9 slide, in inches.
SLIDE_W = 13.333
SLIDE_H = 7.5

INK = RGBColor(0x1F, 0x1F, 0x1F)
EDGE = RGBColor(0x40, 0x40, 0x40)
FILL_TERMINATOR = RGBColor(0xE2, 0xEF, 0xDA)
FILL_PROCESS = RGBColor(0xFF, 0xFF, 0xFF)
FILL_DECISION = RGBColor(0xFF, 0xF2, 0xCC)
FILL_IO = RGBColor(0xDD, 0xEB, 0xF7)

# Shape sizes in inches.
OVAL_W, OVAL_H = 1.6, 0.42
BOX_W, BOX_H = 2.0, 0.42
DIA_W, DIA_H = 2.6, 0.72
PARA_W, PARA_H = 2.4, 0.42
PARA_ADJ = 0.25  # parallelogram slant, as a fraction of min(w, h)
# Horizontal offset of a parallelogram's left/right edge midpoints from its
# bounding box: half of the top-edge inset.
PARA_SLANT = PARA_ADJ * min(PARA_W, PARA_H) / 2

# Connection-site indices of the preset geometries (rect, diamond, parallelogram
# share one order; ellipse runs counter-clockwise from the top).
SITE_TOP, SITE_LEFT, SITE_BOTTOM, SITE_RIGHT = 0, 1, 2, 3
OVAL_TOP, OVAL_LEFT, OVAL_BOTTOM = 0, 2, 4

# Vertical layout: one column of eight shapes, evenly spaced.
MARGIN = 0.35
COLUMN_H = [OVAL_H, BOX_H, DIA_H, DIA_H, DIA_H, DIA_H, PARA_H, BOX_H]
GAP = (SLIDE_H - 2 * MARGIN - sum(COLUMN_H)) / (len(COLUMN_H) - 1)

# Horizontal layout, relative to the column centre XC.
LOOP_X = 1.75  # the left-hand loop runs this far left of the column
JOIN_X = 4.9   # the right-hand join line runs this far right of the column
XC = SLIDE_W / 2 - (JOIN_X - LOOP_X) / 2  # centres the whole drawing

PRINT_GAP = 0.6  # gap between a diamond's right vertex and a print shape
END_GAP = 0.7    # gap between the "i <= 100" diamond and End
PRINT_CX = XC + DIA_W / 2 + PRINT_GAP + PARA_W / 2
END_CX = XC + DIA_W / 2 + END_GAP + OVAL_W / 2
JOIN_CX = XC + JOIN_X

tops = []
y = MARGIN
for h in COLUMN_H:
    tops.append(y)
    y += h + GAP
mids = [t + h / 2 for t, h in zip(tops, COLUMN_H)]

prs = Presentation()
prs.slide_width = Emu(12192000)  # 13.333 in
prs.slide_height = Emu(6858000)  # 7.5 in
blank = next(layout for layout in prs.slide_layouts if layout.name == "Blank")
slide = prs.slides.add_slide(blank)  # blank layout: no title placeholder


def node(kind, name, cx, cy, w, h, fill, text):
    shp = slide.shapes.add_shape(
        kind, Inches(cx - w / 2), Inches(cy - h / 2), Inches(w), Inches(h)
    )
    if kind == MSO_SHAPE.PARALLELOGRAM:
        shp.adjustments[0] = PARA_ADJ
    shp.name = name
    shp.fill.solid()
    shp.fill.fore_color.rgb = fill
    shp.line.color.rgb = EDGE
    shp.line.width = Pt(1.25)
    shp.shadow.inherit = False
    tf = shp.text_frame
    tf.word_wrap = False
    tf.auto_size = MSO_AUTO_SIZE.NONE
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    tf.margin_left = tf.margin_right = Inches(0.03)
    tf.margin_top = tf.margin_bottom = 0
    para = tf.paragraphs[0]
    para.alignment = PP_ALIGN.CENTER
    run = para.add_run()
    run.text = text
    run.font.size = Pt(14)
    run.font.color.rgb = INK
    return shp


def style_connector(c, src, dst, head, name):
    c.name = name
    c.line.color.rgb = EDGE
    c.line.width = Pt(1.5)
    if head:
        tail = etree.SubElement(c.line._get_or_add_ln(), qn("a:tailEnd"))
        tail.set("type", "triangle")
        tail.set("w", "med")
        tail.set("len", "med")
    # Cancel the theme's effect style (a drop shadow) that connectors inherit.
    c._element.spPr.append(etree.Element(qn("a:effectLst")))
    if src is not None:
        c._connect_begin_to(*src)
    if dst is not None:
        c._connect_end_to(*dst)
    return c


def arrow(bx, by, ex, ey, src=None, dst=None, head=True, name="Arrow"):
    c = slide.shapes.add_connector(
        MSO_CONNECTOR.STRAIGHT, Inches(bx), Inches(by), Inches(ex), Inches(ey)
    )
    return style_connector(c, src, dst, head, name)


def label(text, x, y, w, h, align):
    tb = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tb.name = f"Label {text}"
    tf = tb.text_frame
    tf.word_wrap = False
    tf.auto_size = MSO_AUTO_SIZE.NONE
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
    para = tf.paragraphs[0]
    para.alignment = align
    run = para.add_run()
    run.text = text
    run.font.size = Pt(12)
    run.font.color.rgb = INK


def label_beside_vertical(text, gap_mid):
    """'yes'/'no' to the right of a vertical arrow, centred in its gap."""
    label(text, XC + 0.14, gap_mid - 0.13, 0.5, 0.26, PP_ALIGN.LEFT)


def label_above_horizontal(text, x1, x2, y):
    """'yes'/'no' sitting just above a horizontal arrow spanning x1..x2 at y."""
    label(text, x1, y - 0.26, x2 - x1, 0.22, PP_ALIGN.CENTER)


# ---- Nodes -----------------------------------------------------------------
start = node(MSO_SHAPE.OVAL, "Start", XC, mids[0], OVAL_W, OVAL_H,
             FILL_TERMINATOR, "Start")
i_init = node(MSO_SHAPE.RECTANGLE, "i = 1", XC, mids[1], BOX_W, BOX_H,
              FILL_PROCESS, "i = 1")
cond = node(MSO_SHAPE.DIAMOND, "i <= 100", XC, mids[2], DIA_W, DIA_H,
            FILL_DECISION, "i <= 100")
d15 = node(MSO_SHAPE.DIAMOND, "i % 15 == 0", XC, mids[3], DIA_W, DIA_H,
           FILL_DECISION, "i % 15 == 0")
d3 = node(MSO_SHAPE.DIAMOND, "i % 3 == 0", XC, mids[4], DIA_W, DIA_H,
          FILL_DECISION, "i % 3 == 0")
d5 = node(MSO_SHAPE.DIAMOND, "i % 5 == 0", XC, mids[5], DIA_W, DIA_H,
          FILL_DECISION, "i % 5 == 0")
print_i = node(MSO_SHAPE.PARALLELOGRAM, "print i", XC, mids[6], PARA_W, PARA_H,
               FILL_IO, "print i")
inc = node(MSO_SHAPE.RECTANGLE, "i = i + 1", XC, mids[7], BOX_W, BOX_H,
           FILL_PROCESS, "i = i + 1")
end = node(MSO_SHAPE.OVAL, "End", END_CX, mids[2], OVAL_W, OVAL_H,
           FILL_TERMINATOR, "End")
p_fizzbuzz = node(MSO_SHAPE.PARALLELOGRAM, 'print "FizzBuzz"', PRINT_CX, mids[3],
                  PARA_W, PARA_H, FILL_IO, 'print "FizzBuzz"')
p_fizz = node(MSO_SHAPE.PARALLELOGRAM, 'print "Fizz"', PRINT_CX, mids[4],
              PARA_W, PARA_H, FILL_IO, 'print "Fizz"')
p_buzz = node(MSO_SHAPE.PARALLELOGRAM, 'print "Buzz"', PRINT_CX, mids[5],
              PARA_W, PARA_H, FILL_IO, 'print "Buzz"')

# ---- Main column, top to bottom ---------------------------------------------
arrow(XC, tops[0] + OVAL_H, XC, tops[1],
      src=(start, OVAL_BOTTOM), dst=(i_init, SITE_TOP), name="Arrow Start -> i = 1")
arrow(XC, tops[1] + BOX_H, XC, tops[2],
      src=(i_init, SITE_BOTTOM), dst=(cond, SITE_TOP), name="Arrow i = 1 -> i <= 100")

# i <= 100 -> i % 15 == 0 ("yes")
gap_mid = tops[2] + DIA_H + GAP / 2
arrow(XC, tops[2] + DIA_H, XC, tops[3],
      src=(cond, SITE_BOTTOM), dst=(d15, SITE_TOP), name="Arrow i <= 100 -> i % 15 (yes)")
label_beside_vertical("yes", gap_mid)

# i % 15 == 0 -> i % 3 == 0 -> i % 5 == 0 -> print i (all "no")
gap_mid = tops[3] + DIA_H + GAP / 2
arrow(XC, tops[3] + DIA_H, XC, tops[4],
      src=(d15, SITE_BOTTOM), dst=(d3, SITE_TOP), name="Arrow i % 15 -> i % 3 (no)")
label_beside_vertical("no", gap_mid)

gap_mid = tops[4] + DIA_H + GAP / 2
arrow(XC, tops[4] + DIA_H, XC, tops[5],
      src=(d3, SITE_BOTTOM), dst=(d5, SITE_TOP), name="Arrow i % 3 -> i % 5 (no)")
label_beside_vertical("no", gap_mid)

gap_mid = tops[5] + DIA_H + GAP / 2
arrow(XC, tops[5] + DIA_H, XC, tops[6],
      src=(d5, SITE_BOTTOM), dst=(print_i, SITE_TOP), name="Arrow i % 5 -> print i (no)")
label_beside_vertical("no", gap_mid)

arrow(XC, tops[6] + PARA_H, XC, tops[7],
      src=(print_i, SITE_BOTTOM), dst=(inc, SITE_TOP), name="Arrow print i -> i = i + 1")

# ---- Exit to End: i <= 100 -> End ("no") -----------------------------------
x_start = XC + DIA_W / 2
x_end = END_CX - OVAL_W / 2
arrow(x_start, mids[2], x_end, mids[2],
      src=(cond, SITE_RIGHT), dst=(end, OVAL_LEFT), name="Arrow i <= 100 -> End (no)")
label_above_horizontal("no", x_start, x_end, mids[2])

# ---- Yes branches: each diamond -> its print --------------------------------
print_left = PRINT_CX - PARA_W / 2
for diamond, prt, row, text in (
    (d15, p_fizzbuzz, 3, "FizzBuzz"),
    (d3, p_fizz, 4, "Fizz"),
    (d5, p_buzz, 5, "Buzz"),
):
    x_end = print_left + PARA_SLANT
    arrow(x_start, mids[row], x_end, mids[row],
          src=(diamond, SITE_RIGHT), dst=(prt, SITE_LEFT),
          name=f"Arrow {diamond.name} -> print {text} (yes)")
    label_above_horizontal("yes", x_start, x_end, mids[row])

# ---- Join: the three prints feed one line down the right side ---------------
print_right_mid = PRINT_CX + PARA_W / 2 - PARA_SLANT
for prt, row, text in ((p_fizzbuzz, 3, "FizzBuzz"), (p_fizz, 4, "Fizz"), (p_buzz, 5, "Buzz")):
    arrow(print_right_mid, mids[row], JOIN_CX, mids[row],
          src=(prt, SITE_RIGHT), head=False, name=f"Join print {text}")
arrow(JOIN_CX, mids[3], JOIN_CX, mids[7], head=False, name="Join line (down)")
arrow(JOIN_CX, mids[7], XC + BOX_W / 2, mids[7],
      dst=(inc, SITE_RIGHT), name="Arrow join -> i = i + 1")

# ---- Loop: i = i + 1 -> round the left side -> i <= 100 --------------------
loop = slide.shapes.add_connector(
    MSO_CONNECTOR.ELBOW,
    Inches(XC - BOX_W / 2), Inches(mids[7]),
    Inches(XC - DIA_W / 2), Inches(mids[2]),
)
# bentConnector3 puts its vertical run at adj1 of the box width, measured from
# the start point (here the right edge, since the connector is flipped).
box_w = (XC - BOX_W / 2) - (XC - DIA_W / 2)
adj = ((XC - BOX_W / 2) - (XC - LOOP_X)) / box_w
prst = loop._element.spPr.find(qn("a:prstGeom"))
av = prst.find(qn("a:avLst"))
if av is None:
    av = etree.SubElement(prst, qn("a:avLst"))
gd = etree.SubElement(av, qn("a:gd"))
gd.set("name", "adj1")
gd.set("fmla", f"val {int(round(adj * 100000))}")
style_connector(loop, src=(inc, SITE_LEFT), dst=(cond, SITE_LEFT),
                head=True, name="Arrow i = i + 1 -> i <= 100 (loop)")

prs.save(OUT)
print(f"wrote {OUT}")
