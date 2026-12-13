"""Write fizzbuzz.pptx: one slide holding a FizzBuzz flowchart and nothing else."""

from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_CONNECTOR, MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, MSO_AUTO_SIZE, PP_ALIGN
from pptx.oxml.ns import qn
from pptx.util import Inches, Pt
from lxml import etree

OUT = "fizzbuzz.pptx"

# Slide: 16:9
SLIDE_W = 13.333
SLIDE_H = 7.5

# Shape sizes (inches)
W_TERM = 1.40    # Start / End ovals
W_PROC = 1.70    # rectangles
W_DEC = 2.20     # diamonds
W_IO = 2.50      # parallelograms
H_SMALL = 0.42   # ovals, rectangles, parallelograms
H_DEC = 0.70     # diamonds
GAP = 0.35       # vertical gap between stacked shapes
PARA_ADJ = 0.25  # parallelogram slant as a fraction of the shorter side (python-pptx default)

# Horizontal layout (inches, relative to the column centre cx)
YES_LEN = 0.75   # length of the horizontal "yes" arrows into the prints
NO_LEN = 0.75    # length of the horizontal "no" arrow into End
LOOP_DX = -1.55  # x of the vertical return line on the left
BUS_DX = W_DEC / 2 + YES_LEN + W_IO + 0.40  # x of the vertical join line on the right

# Styling
LINE_RGB = RGBColor(0x33, 0x41, 0x55)
TEXT_RGB = RGBColor(0x1E, 0x29, 0x3B)
TERM_FILL = RGBColor(0xDB, 0xEA, 0xFE)
PROC_FILL = RGBColor(0xFF, 0xFF, 0xFF)
DEC_FILL = RGBColor(0xFE, 0xF3, 0xC7)
IO_FILL = RGBColor(0xDC, 0xFC, 0xE7)
FONT_PT = 14
LABEL_PT = 12
LINE_PT = 1.25

KIND_TO_SHAPE = {
    "term": MSO_SHAPE.OVAL,
    "proc": MSO_SHAPE.RECTANGLE,
    "dec": MSO_SHAPE.DIAMOND,
    "io": MSO_SHAPE.PARALLELOGRAM,
}
KIND_TO_FILL = {"term": TERM_FILL, "proc": PROC_FILL, "dec": DEC_FILL, "io": IO_FILL}


def strip_style(shape):
    """Remove the theme style reference so no theme shadow or effect is applied."""
    style = shape._element.find(qn("p:style"))
    if style is not None:
        shape._element.remove(style)


def add_box(slide, kind, x, y, w, h, text):
    shape = slide.shapes.add_shape(KIND_TO_SHAPE[kind], Inches(x), Inches(y), Inches(w), Inches(h))
    strip_style(shape)
    shape.fill.solid()
    shape.fill.fore_color.rgb = KIND_TO_FILL[kind]
    shape.line.color.rgb = LINE_RGB
    shape.line.width = Pt(LINE_PT)
    tf = shape.text_frame
    tf.word_wrap = False
    tf.auto_size = MSO_AUTO_SIZE.NONE
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
    p = tf.paragraphs[0]
    p.alignment = PP_ALIGN.CENTER
    run = p.add_run()
    run.text = text
    run.font.size = Pt(FONT_PT)
    run.font.color.rgb = TEXT_RGB
    return shape


def add_line(slide, points, arrow=False):
    """Draw a polyline through points (inches); arrowhead at the last point if arrow."""
    if len(points) == 2:
        (x1, y1), (x2, y2) = points
        shape = slide.shapes.add_connector(
            MSO_CONNECTOR.STRAIGHT, Inches(x1), Inches(y1), Inches(x2), Inches(y2)
        )
        strip_style(shape)
    else:
        builder = slide.shapes.build_freeform(Inches(points[0][0]), Inches(points[0][1]), scale=1.0)
        builder.add_line_segments([(Inches(x), Inches(y)) for x, y in points[1:]], close=False)
        shape = builder.convert_to_shape()
        strip_style(shape)
        shape.fill.background()
    shape.line.color.rgb = LINE_RGB
    shape.line.width = Pt(LINE_PT)
    if arrow:
        # tailEnd is the end of the path; it must come after the colour/width children.
        ln = shape.line._get_or_add_ln()
        tail = etree.SubElement(ln, qn("a:tailEnd"))
        tail.set("type", "triangle")
        tail.set("w", "med")
        tail.set("len", "med")
    return shape


def add_label(slide, text, x, y, w=0.6, h=0.24):
    tb = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = tb.text_frame
    tf.word_wrap = False
    tf.auto_size = MSO_AUTO_SIZE.NONE
    tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
    p = tf.paragraphs[0]
    p.alignment = PP_ALIGN.LEFT
    run = p.add_run()
    run.text = text
    run.font.size = Pt(LABEL_PT)
    run.font.color.rgb = TEXT_RGB
    return tb


def build(slide):
    # Column order and heights, top to bottom:
    # Start, i = 1, i <= 100, i % 15, i % 3, i % 5, print i, i = i + 1
    heights = [H_SMALL, H_SMALL, H_DEC, H_DEC, H_DEC, H_DEC, H_SMALL, H_SMALL]
    total = sum(heights) + GAP * (len(heights) - 1)
    y = (SLIDE_H - total) / 2
    tops = []
    for h in heights:
        tops.append(y)
        y += h + GAP

    # Column centre, chosen so the whole figure is horizontally centred.
    content_mid = (LOOP_DX + BUS_DX) / 2
    cx = SLIDE_W / 2 - content_mid

    def cy(i):
        return tops[i] + heights[i] / 2

    # Column shapes
    add_box(slide, "term", cx - W_TERM / 2, tops[0], W_TERM, H_SMALL, "Start")
    add_box(slide, "proc", cx - W_PROC / 2, tops[1], W_PROC, H_SMALL, "i = 1")
    add_box(slide, "dec", cx - W_DEC / 2, tops[2], W_DEC, H_DEC, "i <= 100")
    add_box(slide, "dec", cx - W_DEC / 2, tops[3], W_DEC, H_DEC, "i % 15 == 0")
    add_box(slide, "dec", cx - W_DEC / 2, tops[4], W_DEC, H_DEC, "i % 3 == 0")
    add_box(slide, "dec", cx - W_DEC / 2, tops[5], W_DEC, H_DEC, "i % 5 == 0")
    add_box(slide, "io", cx - W_IO / 2, tops[6], W_IO, H_SMALL, "print i")
    add_box(slide, "proc", cx - W_PROC / 2, tops[7], W_PROC, H_SMALL, "i = i + 1")

    # Right-hand shapes
    end_left = cx + W_DEC / 2 + NO_LEN
    print_left = cx + W_DEC / 2 + YES_LEN
    add_box(slide, "term", end_left, cy(2) - H_SMALL / 2, W_TERM, H_SMALL, "End")
    add_box(slide, "io", print_left, cy(3) - H_SMALL / 2, W_IO, H_SMALL, 'print "FizzBuzz"')
    add_box(slide, "io", print_left, cy(4) - H_SMALL / 2, W_IO, H_SMALL, 'print "Fizz"')
    add_box(slide, "io", print_left, cy(5) - H_SMALL / 2, W_IO, H_SMALL, 'print "Buzz"')

    # Column arrows (straight down) and their labels
    for k in range(7):
        x0, y0 = cx, tops[k] + heights[k]
        y1 = tops[k + 1]
        add_line(slide, [(x0, y0), (x0, y1)], arrow=True)
        if k == 2:
            add_label(slide, "yes", cx + 0.08, y0 + (GAP - 0.24) / 2)
        elif k in (3, 4, 5):
            add_label(slide, "no", cx + 0.08, y0 + (GAP - 0.24) / 2)

    # Arrow from i <= 100 to End
    add_line(slide, [(cx + W_DEC / 2, cy(2)), (end_left, cy(2))], arrow=True)
    add_label(slide, "no", cx + W_DEC / 2 + 0.10, cy(2) - 0.27)

    # Yes arrows from the three divisor diamonds to their prints.
    # Parallelogram sides are slanted by o; at mid-height the left edge is at
    # left + o/2 and the right edge is at right - o/2.
    o = min(W_IO, H_SMALL) * PARA_ADJ
    for row in (3, 4, 5):
        add_line(slide, [(cx + W_DEC / 2, cy(row)), (print_left + o / 2, cy(row))], arrow=True)
        add_label(slide, "yes", cx + W_DEC / 2 + 0.10, cy(row) - 0.27)

    # Prints join into one line down the right side, ending at i = i + 1.
    bus_x = cx + BUS_DX
    print_right_mid = print_left + W_IO - o / 2
    for row in (3, 4, 5):
        add_line(slide, [(print_right_mid, cy(row)), (bus_x, cy(row))])
    add_line(
        slide,
        [(bus_x, cy(3)), (bus_x, cy(7)), (cx + W_PROC / 2, cy(7))],
        arrow=True,
    )

    # Return line from i = i + 1, round the left side, into i <= 100.
    add_line(
        slide,
        [
            (cx - W_PROC / 2, cy(7)),
            (cx + LOOP_DX, cy(7)),
            (cx + LOOP_DX, cy(2)),
            (cx - W_DEC / 2, cy(2)),
        ],
        arrow=True,
    )


def main():
    prs = Presentation()
    prs.slide_width = Inches(SLIDE_W)
    prs.slide_height = Inches(SLIDE_H)
    prs.core_properties.title = ""
    slide = prs.slides.add_slide(prs.slide_layouts[6])  # Blank layout: no placeholders
    build(slide)
    prs.save(OUT)
    print(f"wrote {OUT}")


if __name__ == "__main__":
    main()
