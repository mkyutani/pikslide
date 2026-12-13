"""Draw a FizzBuzz flowchart on a single slide and save it as fizzbuzz.pptx."""

from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_CONNECTOR, MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, MSO_AUTO_SIZE, PP_ALIGN
from pptx.oxml.ns import qn
from pptx.util import Emu, Inches, Pt

SLIDE_W, SLIDE_H = 13.333, 7.5  # inches (16:9)

FONT = "Calibri"
SHAPE_PT = 14
LABEL_PT = 12
LINE_PT = 1.5
LINE_RGB = RGBColor(0x40, 0x40, 0x40)
TEXT_RGB = RGBColor(0x1F, 0x1F, 0x1F)

# Shape sizes (inches): width, height
OVAL = (1.4, 0.45)
RECT = (1.6, 0.45)
DIAMOND = (2.4, 0.72)
PARA = (2.4, 0.45)
PARA_ADJ = 0.25  # parallelogram slant as a fraction of min(w, h)

STYLE = {
    "oval": (MSO_SHAPE.OVAL, RGBColor(0xD9, 0xEA, 0xD3), RGBColor(0x38, 0x76, 0x1D)),
    "rect": (MSO_SHAPE.RECTANGLE, RGBColor(0xDA, 0xE8, 0xFC), RGBColor(0x2F, 0x55, 0x97)),
    "diamond": (MSO_SHAPE.DIAMOND, RGBColor(0xFF, 0xF2, 0xCC), RGBColor(0xB8, 0x86, 0x0B)),
    "para": (MSO_SHAPE.PARALLELOGRAM, RGBColor(0xF4, 0xE1, 0xF0), RGBColor(0x8E, 0x44, 0x7D)),
}
SIZE = {"oval": OVAL, "rect": RECT, "diamond": DIAMOND, "para": PARA}

V_GAP = 0.34       # vertical gap between column shapes
H_ARROW = 1.0      # length of horizontal "yes"/"no" arrows to the right
JOIN_GAP = 0.55    # from the prints' right edges to the joining line
LOOP_GAP = 0.6     # from the widest column shape to the loop-back line


class Box:
    """A placed shape: kind, centre and size in inches."""

    def __init__(self, kind, text, cx, cy):
        self.kind, self.text, self.cx, self.cy = kind, text, cx, cy
        self.w, self.h = SIZE[kind]

    @property
    def top(self):
        return self.cy - self.h / 2

    @property
    def bottom(self):
        return self.cy + self.h / 2

    @property
    def left(self):
        return self.cx - self.w / 2

    @property
    def right(self):
        return self.cx + self.w / 2

    def slant(self):
        return PARA_ADJ * min(self.w, self.h) if self.kind == "para" else 0.0

    def left_mid(self):
        """Point on the outline at mid-height on the left side."""
        return (self.left + self.slant() / 2, self.cy)

    def right_mid(self):
        """Point on the outline at mid-height on the right side."""
        return (self.right - self.slant() / 2, self.cy)

    def top_mid(self):
        return (self.cx, self.top)

    def bottom_mid(self):
        return (self.cx, self.bottom)


def layout():
    column = [
        ("oval", "Start"),
        ("rect", "i = 1"),
        ("diamond", "i <= 100"),
        ("diamond", "i % 15 == 0"),
        ("diamond", "i % 3 == 0"),
        ("diamond", "i % 5 == 0"),
        ("para", "print i"),
        ("rect", "i = i + 1"),
    ]
    total_h = sum(SIZE[k][1] for k, _ in column) + V_GAP * (len(column) - 1)
    y = (SLIDE_H - total_h) / 2

    # Horizontal extent: loop line on the left, join line on the right.
    widest = max(SIZE[k][0] for k, _ in column)
    loop_offset = widest / 2 + LOOP_GAP                        # left of cx
    right_offset = DIAMOND[0] / 2 + H_ARROW + PARA[0] + JOIN_GAP  # right of cx
    cx = (SLIDE_W - (loop_offset + right_offset)) / 2 + loop_offset

    boxes = {}
    for kind, text in column:
        h = SIZE[kind][1]
        boxes[text] = Box(kind, text, cx, y + h / 2)
        y += h + V_GAP

    side_cx = cx + DIAMOND[0] / 2 + H_ARROW + PARA[0] / 2
    cond = boxes["i <= 100"]
    end = Box("oval", "End", 0, cond.cy)
    end.cx = cx + DIAMOND[0] / 2 + H_ARROW + OVAL[0] / 2
    boxes["End"] = end
    for cond_text, print_text in [
        ("i % 15 == 0", 'print "FizzBuzz"'),
        ("i % 3 == 0", 'print "Fizz"'),
        ("i % 5 == 0", 'print "Buzz"'),
    ]:
        boxes[print_text] = Box("para", print_text, side_cx, boxes[cond_text].cy)

    return boxes, cx - loop_offset, cx + right_offset


def style_text(tf, text, size, bold=False):
    tf.word_wrap = False
    tf.auto_size = MSO_AUTO_SIZE.NONE
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    for side in ("margin_left", "margin_right", "margin_top", "margin_bottom"):
        setattr(tf, side, 0)
    p = tf.paragraphs[0]
    p.alignment = PP_ALIGN.CENTER
    run = p.add_run()
    run.text = text
    run.font.name = FONT
    run.font.size = Pt(size)
    run.font.bold = bold
    run.font.color.rgb = TEXT_RGB


def add_box(shapes, box):
    shape_type, fill, line = STYLE[box.kind]
    sp = shapes.add_shape(
        shape_type, Inches(box.left), Inches(box.top), Inches(box.w), Inches(box.h)
    )
    if box.kind == "para":
        sp.adjustments[0] = PARA_ADJ
    sp.shadow.inherit = False
    sp.fill.solid()
    sp.fill.fore_color.rgb = fill
    sp.line.color.rgb = line
    sp.line.width = Pt(LINE_PT)
    style_text(sp.text_frame, box.text, SHAPE_PT)
    return sp


def finish_line(shape, arrow):
    shape.line.color.rgb = LINE_RGB
    shape.line.width = Pt(LINE_PT)
    ln = shape.line._get_or_add_ln()
    ln.set("cap", "flat")
    for tag in ("a:round", "a:bevel", "a:miter", "a:headEnd", "a:tailEnd"):
        for el in ln.findall(qn(tag)):
            ln.remove(el)
    ln.append(ln.makeelement(qn("a:miter"), {"lim": "800000"}))
    if arrow:
        ln.append(ln.makeelement(qn("a:tailEnd"), {"type": "triangle", "w": "med", "len": "med"}))


def add_path(shapes, points, arrow=True):
    """A polyline through `points` (inches); arrowhead at the last point."""
    if len(points) == 2:
        (x1, y1), (x2, y2) = points
        conn = shapes.add_connector(
            MSO_CONNECTOR.STRAIGHT, Inches(x1), Inches(y1), Inches(x2), Inches(y2)
        )
        # Drop the theme style reference, which adds a soft shadow to connectors.
        for style in conn._element.findall(qn("p:style")):
            conn._element.remove(style)
        finish_line(conn, arrow)
        return conn
    emu = [(Inches(x), Inches(y)) for x, y in points]
    builder = shapes.build_freeform(emu[0][0], emu[0][1], scale=1.0)
    builder.add_line_segments(emu[1:], close=False)
    ff = builder.convert_to_shape()
    ff.fill.background()
    ff.shadow.inherit = False
    finish_line(ff, arrow)
    return ff


def add_label(shapes, text, left, top, width=0.42, height=0.24):
    tb = shapes.add_textbox(Inches(left), Inches(top), Inches(width), Inches(height))
    style_text(tb.text_frame, text, LABEL_PT)
    tb.text_frame.paragraphs[0].alignment = PP_ALIGN.LEFT
    return tb


def main():
    prs = Presentation()
    prs.slide_width = Inches(SLIDE_W)
    prs.slide_height = Inches(SLIDE_H)
    slide = prs.slides.add_slide(prs.slide_layouts[6])  # blank: no placeholders
    shapes = slide.shapes

    b, loop_x, join_x = layout()

    for box in b.values():
        add_box(shapes, box)

    # Main column: straight arrows between consecutive shapes.
    column = ["Start", "i = 1", "i <= 100", "i % 15 == 0", "i % 3 == 0",
              "i % 5 == 0", "print i", "i = i + 1"]
    for upper, lower in zip(column, column[1:]):
        add_path(shapes, [b[upper].bottom_mid(), b[lower].top_mid()])

    # Labels on the downward arrows out of the diamonds, right of the line.
    for name, text in [("i <= 100", "yes"), ("i % 15 == 0", "no"),
                       ("i % 3 == 0", "no"), ("i % 5 == 0", "no")]:
        d = b[name]
        add_label(shapes, text, d.cx + 0.09, d.bottom + (V_GAP - 0.24) / 2)

    # i <= 100 --no--> End
    cond, end = b["i <= 100"], b["End"]
    add_path(shapes, [(cond.right, cond.cy), (end.left, end.cy)])
    mid = (cond.right + end.left) / 2
    add_label(shapes, "no", mid - 0.21, cond.cy - 0.29).text_frame.paragraphs[0].alignment = PP_ALIGN.CENTER

    # Diamonds --yes--> prints
    prints = []
    for cond_text, print_text in [("i % 15 == 0", 'print "FizzBuzz"'),
                                  ("i % 3 == 0", 'print "Fizz"'),
                                  ("i % 5 == 0", 'print "Buzz"')]:
        d, p = b[cond_text], b[print_text]
        px, py = p.left_mid()
        add_path(shapes, [(d.right, d.cy), (px, py)])
        mid = (d.right + px) / 2
        add_label(shapes, "yes", mid - 0.21, d.cy - 0.29).text_frame.paragraphs[0].alignment = PP_ALIGN.CENTER
        prints.append(p)

    # Prints join one line down the right side, into i = i + 1.
    inc = b["i = i + 1"]
    first = prints[0]
    add_path(shapes, [first.right_mid(), (join_x, first.cy), (join_x, inc.cy),
                      (inc.right, inc.cy)])
    for p in prints[1:]:
        add_path(shapes, [p.right_mid(), (join_x, p.cy)], arrow=False)

    # i = i + 1 loops round the left side back into i <= 100.
    add_path(shapes, [(inc.left, inc.cy), (loop_x, inc.cy), (loop_x, cond.cy),
                      (cond.left, cond.cy)])

    prs.save("fizzbuzz.pptx")
    print("wrote fizzbuzz.pptx")


if __name__ == "__main__":
    main()
