#!/usr/bin/env python3
"""Write fizzbuzz.pptx: one slide holding a FizzBuzz flowchart and nothing else.

Run from the directory that should receive the file:  python make_slide.py
"""

from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_CONNECTOR, MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, MSO_AUTO_SIZE, PP_ALIGN
from pptx.oxml.xmlchemy import OxmlElement
from pptx.util import Emu, Inches, Pt

OUT_PATH = "fizzbuzz.pptx"

# Widescreen 16:9 slide. All layout below is computed in inches.
SLIDE_W_EMU = 12192000
SLIDE_H_EMU = 6858000
SLIDE_W = SLIDE_W_EMU / 914400  # 13.333 in
SLIDE_H = SLIDE_H_EMU / 914400  # 7.5 in

# Column stacking.
TOP = 0.35     # top edge of the Start oval
GAP = 0.26     # vertical gap between stacked shapes (= arrow length)
H_FLAT = 0.46  # ovals, rectangles and parallelograms
H_DIA = 0.78   # diamonds

# Shape widths.
W_OVAL = 1.6
W_RECT = 1.6
W_DIA = 2.4
W_PARA = 2.5
PARA_ADJ = 0.25  # parallelogram skew as a fraction of min(width, height)

# Horizontal offsets from the column centre, in inches.
LOOP_DX = -2.0  # loop-back line (i = i + 1 back to i <= 100)
PRINT_DX = 3.3  # centre of the print column
END_DX = 3.0    # centre of the End oval
JOIN_DX = 5.1   # vertical line that gathers the three prints

# Centre the whole diagram, which spans from LOOP_DX to JOIN_DX.
COLUMN_X = (SLIDE_W - (JOIN_DX - LOOP_DX)) / 2 - LOOP_DX

INK = RGBColor(0x1A, 0x1A, 0x1A)
OUTLINE = RGBColor(0x1F, 0x3A, 0x5F)
LINE = RGBColor(0x33, 0x33, 0x33)
FILL_TERMINAL = RGBColor(0xDC, 0xE9, 0xF5)
FILL_PROCESS = RGBColor(0xFF, 0xFF, 0xFF)
FILL_DECISION = RGBColor(0xFF, 0xF4, 0xD6)
FILL_IO = RGBColor(0xE4, 0xF2, 0xE4)

NODE_PT = 14
LABEL_PT = 12


class Node:
    """A flowchart shape plus the outline points where arrows attach to it."""

    def __init__(self, slide, kind, text, cx, cy, w, h, fill):
        self.cx, self.cy, self.w, self.h = cx, cy, w, h
        self.top, self.bottom = cy - h / 2, cy + h / 2
        # A parallelogram's mid-height sides sit inset from its bounding box
        # by half the skew; other shapes touch the box at mid-height.
        if kind == MSO_SHAPE.PARALLELOGRAM:
            self.inset = PARA_ADJ * min(w, h) / 2
        else:
            self.inset = 0.0

        shp = slide.shapes.add_shape(
            kind, Inches(cx - w / 2), Inches(self.top), Inches(w), Inches(h)
        )
        shp.name = text
        if kind == MSO_SHAPE.PARALLELOGRAM:
            shp.adjustments[0] = PARA_ADJ
        shp.fill.solid()
        shp.fill.fore_color.rgb = fill
        shp.line.color.rgb = OUTLINE
        shp.line.width = Pt(1.5)
        shp.shadow.inherit = False

        tf = shp.text_frame
        tf.word_wrap = False
        tf.auto_size = MSO_AUTO_SIZE.NONE
        tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
        tf.vertical_anchor = MSO_ANCHOR.MIDDLE
        p = tf.paragraphs[0]
        p.alignment = PP_ALIGN.CENTER
        run = p.add_run()
        run.text = text
        run.font.size = Pt(NODE_PT)
        run.font.color.rgb = INK
        self.shape = shp

    def up(self):
        return (self.cx, self.top)

    def down(self):
        return (self.cx, self.bottom)

    def left(self):
        return (self.cx - self.w / 2 + self.inset, self.cy)

    def right(self):
        return (self.cx + self.w / 2 - self.inset, self.cy)


def style_line(shape, arrow):
    shape.line.color.rgb = LINE
    shape.line.width = Pt(1.5)
    if arrow:
        # tailEnd decorates the last point of the path, which is the arrow tip.
        tail = OxmlElement("a:tailEnd")
        tail.set("type", "triangle")
        tail.set("w", "med")
        tail.set("len", "med")
        shape.line._get_or_add_ln().append(tail)
    # Override the theme's default effects (shadow) so lines render crisply.
    shape._element.spPr.append(OxmlElement("a:effectLst"))


def add_segment(slide, x1, y1, x2, y2, arrow=True):
    conn = slide.shapes.add_connector(
        MSO_CONNECTOR.STRAIGHT, Inches(x1), Inches(y1), Inches(x2), Inches(y2)
    )
    style_line(conn, arrow)
    return conn


def add_path(slide, points, arrow=True):
    """Open polyline through points (in inches), used for elbow routes."""
    emu = [(Inches(x), Inches(y)) for x, y in points]
    builder = slide.shapes.build_freeform(emu[0][0], emu[0][1], scale=1.0)
    builder.add_line_segments(emu[1:], close=False)
    shp = builder.convert_to_shape()
    shp.fill.background()
    style_line(shp, arrow)
    return shp


def add_label(slide, left, top, text):
    box = slide.shapes.add_textbox(Inches(left), Inches(top), Inches(0.5), Inches(0.24))
    box.name = f"label {text}"
    tf = box.text_frame
    tf.word_wrap = False
    tf.auto_size = MSO_AUTO_SIZE.NONE
    tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    p = tf.paragraphs[0]
    p.alignment = PP_ALIGN.LEFT
    run = p.add_run()
    run.text = text
    run.font.size = Pt(LABEL_PT)
    run.font.color.rgb = INK


def build():
    prs = Presentation()
    prs.slide_width = Emu(SLIDE_W_EMU)
    prs.slide_height = Emu(SLIDE_H_EMU)
    blank = next(layout for layout in prs.slide_layouts if layout.name == "Blank")
    slide = prs.slides.add_slide(blank)

    cx = COLUMN_X

    # Main column, top to bottom.
    column = [
        ("Start", MSO_SHAPE.OVAL, H_FLAT, W_OVAL, FILL_TERMINAL),
        ("i = 1", MSO_SHAPE.RECTANGLE, H_FLAT, W_RECT, FILL_PROCESS),
        ("i <= 100", MSO_SHAPE.DIAMOND, H_DIA, W_DIA, FILL_DECISION),
        ("i % 15 == 0", MSO_SHAPE.DIAMOND, H_DIA, W_DIA, FILL_DECISION),
        ("i % 3 == 0", MSO_SHAPE.DIAMOND, H_DIA, W_DIA, FILL_DECISION),
        ("i % 5 == 0", MSO_SHAPE.DIAMOND, H_DIA, W_DIA, FILL_DECISION),
        ("print i", MSO_SHAPE.PARALLELOGRAM, H_FLAT, W_PARA, FILL_IO),
        ("i = i + 1", MSO_SHAPE.RECTANGLE, H_FLAT, W_RECT, FILL_PROCESS),
    ]
    nodes = []
    y = TOP
    for text, kind, h, w, fill in column:
        nodes.append(Node(slide, kind, text, cx, y + h / 2, w, h, fill))
        y += h + GAP
    start, init, test100, test15, test3, test5, print_i, step = nodes

    # Straight down arrows between consecutive shapes in the column.
    for upper, lower in zip(nodes, nodes[1:]):
        add_segment(slide, *upper.down(), *lower.up())

    def gap_label(upper, lower, text):
        mid = (upper.bottom + lower.top) / 2
        add_label(slide, cx + 0.1, mid - 0.12, text)

    gap_label(test100, test15, "yes")
    gap_label(test15, test3, "no")
    gap_label(test3, test5, "no")
    gap_label(test5, print_i, "no")

    def side_label(point, text):
        # Sits just above a horizontal arrow that leaves `point`.
        add_label(slide, point[0] + 0.1, point[1] - 0.30, text)

    # End oval, to the right of i <= 100.
    end = Node(
        slide, MSO_SHAPE.OVAL, "End", cx + END_DX, test100.cy, W_OVAL, H_FLAT, FILL_TERMINAL
    )
    add_segment(slide, *test100.right(), *end.left())
    side_label(test100.right(), "no")

    # The three print shapes, each reached by a "yes" arrow from its diamond.
    fizzbuzz = Node(
        slide, MSO_SHAPE.PARALLELOGRAM, 'print "FizzBuzz"',
        cx + PRINT_DX, test15.cy, W_PARA, H_FLAT, FILL_IO,
    )
    fizz = Node(
        slide, MSO_SHAPE.PARALLELOGRAM, 'print "Fizz"',
        cx + PRINT_DX, test3.cy, W_PARA, H_FLAT, FILL_IO,
    )
    buzz = Node(
        slide, MSO_SHAPE.PARALLELOGRAM, 'print "Buzz"',
        cx + PRINT_DX, test5.cy, W_PARA, H_FLAT, FILL_IO,
    )
    for decision, out in ((test15, fizzbuzz), (test3, fizz), (test5, buzz)):
        add_segment(slide, *decision.right(), *out.left())
        side_label(decision.right(), "yes")

    # The three prints join one line down the right side into i = i + 1.
    join_x = cx + JOIN_DX
    add_path(
        slide,
        [fizzbuzz.right(), (join_x, fizzbuzz.cy), (join_x, step.cy), step.right()],
    )
    add_segment(slide, *fizz.right(), join_x, fizz.cy, arrow=False)
    add_segment(slide, *buzz.right(), join_x, buzz.cy, arrow=False)

    # Loop from i = i + 1 round the left side back into i <= 100.
    loop_x = cx + LOOP_DX
    add_path(
        slide,
        [step.left(), (loop_x, step.cy), (loop_x, test100.cy), test100.left()],
    )

    prs.save(OUT_PATH)
    print(f"wrote {OUT_PATH}")


if __name__ == "__main__":
    build()
