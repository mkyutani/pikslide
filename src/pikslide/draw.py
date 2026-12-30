"""--renderer direct (issue #34): a diagram's PNG, or PDF, drawn by
pikslide itself with Pillow -- where PowerPoint can't be had: a Mac or a
Linux machine, an LLM host's sandbox, a server.

It draws from the layout, not from the deck, what pptx_writer writes, as
PowerPoint draws it: each preset's own outline (pik.outline), filled and
outlined as the deck has it, its shaded faces shaded, turned and
flipped; lines with their arrowheads, sized as PowerPoint sizes them;
text in the fonts `fit` measured with, at the same sizes, where
PowerPoint sets it, a hyperlink underlined; images. Its PDF links where
the deck does, as PowerPoint's does. It draws on the slide the deck
has, so a --template's slide is its size, with the diagram in its
content area; but not the template's background, its master's graphics
or its placeholders.

It can differ from PowerPoint a little: where a line of text breaks, a
baseline by a pixel or so, an arrowhead's or a curve's shape. And it
never shows text overflowing its shape, being drawn in the fonts `fit`
made room for: --check's warnings and --strict tell that.
"""

from __future__ import annotations

import colorsys
import io
import math
import re
import subprocess
import urllib.parse

from PIL import Image, ImageChops, ImageDraw, PdfParser

from .fonts import baseline_ratio
from .pik.layout import (
    LINE_LIKE,
    SHOW_JUMPS,
    Color,
    LayoutResult,
    Shape,
    _rsvg_convert_path,
    arrowheads,
    assign_text_slots,
    drawn_size,
    flatten_shapes,
    label_angle,
    line_points,
    preset_of,
    slide_number,
    string_color,
    string_indents,
    string_link,
)
from .pik.outline import outline
from .pik.text_area import text_rect
from .pptx_writer import (
    _BULLETS,
    _LINE_PITCH,
    FontRun,
    PilFontMetrics,
    _is_east_asian,
    _label_corners,
    _line_label_rects,
    _wrap,
    slide_setup,
)

DPI = 200
"""Pixels to the inch, as pptx_to_png.ps1 exports PowerPoint's."""

# Drawn this many times bigger, then scaled down, for smooth edges; less
# on a slide so big that it would take too much memory.
_SUPERSAMPLE = 3
_MAX_PIXELS = 60_000_000

# A preset's shaded faces (ECMA-376 Part 1, 20.1.10.37): a lighter one is
# the fill blended with that much white, a darker one that much nearer
# black, as PowerPoint draws them (checked: a 0x808080 fill's faces are
# 179, 153, 77 and 103, the last 205/255 of it rather than 0.8).
_SHADES = {"lighten": 0.4, "lightenLess": 0.2, "darken": -0.4, "darkenLess": -50 / 255}

# An arrowhead's width and length, each a multiple of the line's width
# but no less than 0.7mm's, by its size (checked against PowerPoint at
# two widths and the three sizes).
_ARROW_SCALE = {"small": 2.0, None: 3.0, "large": 5.0}
_ARROW_LEAST_BASE = 0.7 / 25.4
# An open arrowhead's instead: the width and length of the V its arms'
# centerlines make, the arms being stroked the line's width round them
# (issue #83: measured on PowerPoint's at 0.2in and 0.3in lines; a
# large one is no longer than this, though its triangle is).
_OPEN_SCALE = {"small": (2.5, 2.0), None: (3.5, 3.0), "large": (5.0, 4.5)}
# How far back from its tip a stealth arrowhead's notch is, of its length.
_STEALTH_NOTCH = 2 / 3

# How much thicker PowerPoint draws a bold it has no bold face for, of
# the size, its strokes grown rightward, its widths kept (checked: BIZ
# UD明朝 Medium at 40pt).
_EMBOLDEN = 1 / 55

# Dashes and gaps, as multiples of the line's width: PowerPoint's `dash`
# and `sysDot`, which pptx_writer writes for `dashed` and `dotted`.
_DASH = (4.0, 3.0)
_DOT = (1.0, 1.0)

# A hyperlink's underline, as multiples of its text's size (measured on
# PowerPoint's in Calibri and Yu Gothic at 20pt): how far below the
# baseline its top is, and how thick it is; in vertical text, on the
# column's right, how far in from its right edge.
_UNDERLINE_BELOW = 0.11
_UNDERLINE_THICKNESS = 0.06
_UNDERLINE_INSET = 0.08

# How far round a line a PDF's link to it reaches (inches), so that a
# level line has a target to click.
_LINE_LINK_REACH = 0.05

# The slides of the deck it draws, the command's: a string's link to
# another is left out of it, and the string drawn as one that links
# nowhere (string_link()).
_SLIDES = 1


def draw(result: LayoutResult, template_path: str | None = None, layout_name: str = "", dpi: int = DPI,
         links: list | None = None) -> Image.Image:
    """`result` drawn on its slide (pptx_writer.slide_setup()), `dpi`
    pixels to the inch. Where it links to (issue #91), if `links` is
    given: each object's and each string's target, with the box round it
    on the slide (left, top, right, bottom, inches), for save()."""
    setup = slide_setup(result, template_path, layout_name)
    painter = _Painter(setup, dpi)
    if links is not None:
        painter.links = links
    for shape in flatten_shapes(result.shapes):
        if shape.kind in LINE_LIKE:
            painter.line(shape)
        elif shape.kind == "image":
            painter.image(shape)
        else:
            painter.block(shape)
    return painter.finish()


def save(image: Image.Image, path: str, fmt: str, dpi: int = DPI, links: list | None = None) -> None:
    """Write `image` to `path` as a PNG, or as a PDF of the same picture
    (`fmt`, "png" or "pdf"), which links where `links`, from draw(), say."""
    if fmt == "pdf":
        image.save(path, "PDF", resolution=float(dpi))
        if links:
            _link_pdf(path, links, image.height * 72 / dpi)
    else:
        image.save(path, "PNG", dpi=(dpi, dpi))


def _link_pdf(path: str, links: list, page_height: float) -> None:
    """Add a link annotation to the one page of the PDF at `path`,
    `page_height` points high, for each of `links` (draw()), as
    PowerPoint's own PDF has them (issue #91, checked): a URL or a file to
    its URI; a slide-show jump, even to a next slide there isn't, and the
    first slide, to the page. Another slide has no page to go to."""
    with open(path, "r+b") as f, PdfParser.PdfParser(f=f, mode="r+b") as pdf:
        page_ref = pdf.pages[0]
        page = {key.name_as_str(): value for key, value in pdf.read_indirect(page_ref).items()}
        pdf.start_writing()
        annots = []
        for (left, top, right, bottom), target in links:
            if target in SHOW_JUMPS or slide_number(target) is not None:
                if target not in SHOW_JUMPS and slide_number(target) != 1:
                    continue
                action = {"Dest": [page_ref, PdfParser.PdfName("Fit")]}
            else:
                action = {"A": PdfParser.PdfDict(S=PdfParser.PdfName("URI"), URI=_pdf_uri(target))}
            annots.append(pdf.write_obj(
                None, Type=PdfParser.PdfName("Annot"), Subtype=PdfParser.PdfName("Link"),
                Rect=[left * 72, page_height - bottom * 72, right * 72, page_height - top * 72],
                Border=[0, 0, 0], **action))
        if annots:
            pdf.write_obj(page_ref, **page, Annots=annots)
            pdf.write_xref_and_trailer()


# A URL's scheme: two letters or more, since one is a Windows drive's.
_SCHEME = re.compile(r"[A-Za-z][A-Za-z0-9+.-]+:")


def _pdf_uri(target: str) -> bytes:
    """`target` as a PDF's URI action has it, in ASCII (ISO 32000-1,
    12.6.4.7). A URL keeps its own escapes, query and fragment, what isn't
    ASCII escaped. A file's path becomes a URI reference: `\\` a `/`, a
    drive's or a share's path a file: URL, and all a path can't hold
    escaped, `%`, `#` and `?` too, which are part of a file's name."""
    if _SCHEME.match(target):
        return urllib.parse.quote(target, safe="!#$%&'()*+,-./:;=?@[]_~").encode("ascii")
    path = target.replace("\\", "/")
    prefix = "file:///" if re.match(r"[A-Za-z]:/", path) else "file:" if path.startswith("//") else ""
    return (prefix + urllib.parse.quote(path, safe="/:")).encode("ascii")


Point = tuple[float, float]


class _Painter:
    def __init__(self, setup, dpi: int):
        self.tf = setup.tf
        self.colors = setup.theme_colors
        self.metrics = PilFontMetrics(theme_fonts=setup.theme_fonts, kern_from=setup.kern_from)
        self.size = (_pixels(self.tf.slide_width, dpi), _pixels(self.tf.slide_height, dpi))
        self.ss = _SUPERSAMPLE
        while self.ss > 1 and self.size[0] * self.size[1] * self.ss**2 > _MAX_PIXELS:
            self.ss -= 1
        self.scale = dpi * self.ss  # canvas pixels to the inch
        self.canvas = Image.new("RGB", (self.size[0] * self.ss, self.size[1] * self.ss), "white")
        self._ratios: dict[tuple[str, int], float] = {}
        self.links: list = []
        """Where each object and string links to, and the box round it
        (draw())."""

    def _link(self, corners: list[Point], target: str | None) -> None:
        """Note that what `corners` (slide inches) are round links to
        `target`, if it links anywhere. Where an object links somewhere,
        its strings' links aren't noted: PowerPoint's PDF has the object's
        alone (checked)."""
        if target is not None:
            xs, ys = [x for x, _ in corners], [y for _, y in corners]
            self.links.append(((min(xs), min(ys), max(xs), max(ys)), target))

    def finish(self) -> Image.Image:
        return self.canvas.reduce(self.ss) if self.ss > 1 else self.canvas

    # -- colors --------------------------------------------------------

    def rgb(self, color: Color | None) -> tuple[int, int, int]:
        """`color` as RGB: a theme color in this slide's theme, `lighter`
        and `darker` applied to its luminance, as PowerPoint applies
        lumMod and lumOff. None is black, as the writer has it."""
        if color is None:
            return (0, 0, 0)
        value = self.colors.get(color.theme_slot, 0) if color.theme_slot else (color.rgb or 0)
        r, g, b = (value >> 16) & 0xFF, (value >> 8) & 0xFF, value & 0xFF
        if color.lum_mod != 1.0 or color.lum_off != 0.0:
            h, light, s = colorsys.rgb_to_hls(r / 255, g / 255, b / 255)
            light = min(1.0, max(0.0, light * color.lum_mod + color.lum_off))
            r, g, b = (round(c * 255) for c in colorsys.hls_to_rgb(h, light, s))
        return (r, g, b)

    # -- block shapes: a preset, its text ------------------------------

    def block(self, shape: Shape) -> None:
        """A preset shape, a box, a circle, ... or a text object: drawn on
        a tile of its own about its center, unturned, then turned."""
        left, top, w, h = self.tf.rect(shape)
        preset = preset_of(shape) or "rect"
        adjust = {}
        if preset == "roundRect" and shape.rad > 0 and min(w, h) > 0:
            adjust["adj"] = min(0.5, shape.rad / min(w, h)) * 100000  # as pptx_writer sets it
        adjust.update(shape.adjust)
        paths = outline(preset, w, h, adjust)

        def flip(p: Point) -> Point:
            return (w - p[0] if shape.flip_h else p[0], h - p[1] if shape.flip_v else p[1])

        paths = [(path, [([flip(p) for p in points], closed) for points, closed in path.subpaths]) for path in paths]
        lines = self._frame_text(shape, preset, w, h, adjust) if shape.texts else []
        lw = 0.0 if shape.kind == "text" or shape.sw < 0 else max(shape.sw, 0.001)

        # The tile: centered on the shape's center, holding all it draws
        # (a callout's tip is outside its box), turned.
        extent = [p for _path, subpaths in paths for points, _ in subpaths for p in points]
        extent += [corner for line in lines for corner in line.corners()]
        pad = lw + 2 * self.ss / self.scale  # and two pixels
        cx, cy = w / 2, h / 2
        if shape.rotate:
            r = max(math.dist((cx, cy), p) for p in extent) + pad
            hx = hy = r
        else:
            hx = max(abs(x - cx) for x, _ in extent) + pad
            hy = max(abs(y - cy) for _, y in extent) + pad
        size = (max(1, math.ceil(2 * hx * self.scale)), max(1, math.ceil(2 * hy * self.scale)))
        tile = Image.new("RGBA", size, (0, 0, 0, 0))
        origin = (size[0] / 2 - cx * self.scale, size[1] / 2 - cy * self.scale)

        def px(p: Point) -> Point:
            return (origin[0] + p[0] * self.scale, origin[1] + p[1] * self.scale)

        fill = None if shape.kind == "text" or shape.fill is None else self.rgb(shape.fill)
        stroke = self.rgb(shape.color)
        for path, subpaths in paths:
            subpaths_px = [([px(p) for p in points], closed) for points, closed in subpaths]
            if fill is not None and path.fill != "none":
                _fill(tile, [points for points, _ in subpaths_px], _shade(fill, path.fill),
                      _opacity(shape.fill))
        for path, subpaths in paths:
            if lw and path.stroke:
                for points, closed in subpaths:
                    self._stroke(ImageDraw.Draw(tile), [px(p) for p in points], closed, lw, stroke, shape)

        if lines:
            text = Image.new("RGBA", size, (0, 0, 0, 0))
            draw = ImageDraw.Draw(text)
            for line in lines:
                line.draw(draw, px)
            if shape.flip_v:
                # PowerPoint turns a flipped shape's text upside down, in place.
                text = text.rotate(180, center=px(lines[0].frame_center))
            tile.alpha_composite(text)
        if shape.rotate:
            tile = tile.rotate(-shape.rotate, resample=Image.Resampling.BICUBIC, center=(size[0] / 2, size[1] / 2))
        at = ((left + cx) * self.scale - size[0] / 2, (top + cy) * self.scale - size[1] / 2)
        self.canvas.paste(tile, (round(at[0]), round(at[1])), tile)

        def on_slide(p: Point) -> Point:
            # Where a point of the tile ends up, turned with it.
            turn = math.radians(shape.rotate)
            dx, dy = p[0] - cx, p[1] - cy
            return (left + cx + dx * math.cos(turn) - dy * math.sin(turn),
                    top + cy + dx * math.sin(turn) + dy * math.cos(turn))

        self._link([on_slide(p) for p in ((0, 0), (w, 0), (0, h), (w, h))], shape.link)
        for line in lines if shape.link is None else []:
            corners = line.box()
            if shape.flip_v:
                fx, fy = lines[0].frame_center
                corners = [(2 * fx - x, 2 * fy - y) for x, y in corners]
            self._link([on_slide(p) for p in corners], line.link)

    def _frame_text(self, shape: Shape, preset: str, w: float, h: float, adjust: dict) -> list[_TextLine]:
        """Where `shape`'s strings go, as pptx_writer._apply_text() sets
        them: in its preset's text rectangle, less `margin` and `vmargin`
        (above/below moving them), in its middle or at its `top` or
        `bottom`, wrapped unless `fit`
        sized the shape to them."""
        l, t, r, b = text_rect(preset, w, h, adjust)
        if shape.flip_h:
            l, r = w - r, w - l
        if shape.flip_v:
            t, b = h - b, h - t
        top = bottom = shape.text_vmargin
        if shape.text_dy > 0:
            bottom += 2 * shape.text_dy
        elif shape.text_dy < 0:
            top += -2 * shape.text_dy
        frame = (l + shape.text_margin, t + top, r - shape.text_margin, b - bottom)
        if shape.vertical:
            return self._layout_columns(shape, frame, wrap=not shape.fit)
        return self._layout_text(shape, frame, wrap=not shape.fit, split=shape.text_split, anchor=shape.anchor)

    def _layout_columns(self, shape: Shape, frame: tuple[float, float, float, float], wrap: bool) -> list[_TextColumn]:
        """`shape`'s strings set vertically in `frame` (`vertical`, issue
        #36), as PowerPoint sets East Asian vertical text: a column for each
        (wrapped, at the frame's height, unless `fit`), a line wide, the
        first on the right, centered as a whole across the frame; each
        aligned along its length as its flags say, ljust to the top
        (checked)."""
        fl, ft, fr, fb = frame
        center = ((fl + fr) / 2, (ft + fb) / 2)
        columns: list[_TextColumn] = []
        for i, (text, flags) in enumerate(shape.texts):
            size_in = self.metrics.size_pt(flags, shape.text_sizes) / 72
            size_px = max(1, round(size_in * self.scale))
            em = size_px / size_in  # pixels to the inch at a whole size_px: breaks lines where layout did
            color = self.rgb(string_color(shape, i, _SLIDES) or Color(rgb=0))
            runs = self.metrics.run_fonts(text, flags, shape.text_sizes, shape.typeface, size_px, shape.lang)
            pieces = _wrap(runs, (fb - ft) * em, _column_advance) if wrap and fb > ft else [runs]
            for column_runs in map(_merged, pieces):
                length = sum(run.column_length() for run in column_runs) / self.scale
                if "ljust" in flags:
                    top = ft
                elif "rjust" in flags:
                    top = fb - length
                else:
                    top = (ft + fb - length) / 2
                ratio = self._baseline(text, flags, shape, size_px)
                columns.append(_TextColumn(top, length, _LINE_PITCH * size_in, ratio * size_in, column_runs, color,
                                           center, string_link(shape, i, _SLIDES)))
        x = center[0] + sum(column.pitch for column in columns) / 2
        for column in columns:
            x -= column.pitch
            column.x = x
        return columns

    def _layout_text(self, shape: Shape, frame: tuple[float, float, float, float], wrap: bool,
                     split: float = 0.0, anchor: str | None = None) -> list[_TextLine]:
        """`shape`'s strings set in `frame` (l, t, r, b inches), a paragraph
        each, at single spacing (_LINE_PITCH), aligned as their flags say, at the `anchor`
        end of the frame (`top`, `bottom`; None, in the middle); too tall
        for it, they run out of it at the other."""
        fl, ft, fr, fb = frame
        first_below = None
        if split > 0:
            slots = assign_text_slots(shape.texts)
            first_below = next(i for i, slot in enumerate(slots) if slot.startswith("below"))
        center = ((fl + fr) / 2, (ft + fb) / 2)
        indents = string_indents(self.metrics, shape)
        lines: list[_TextLine] = []
        for i, (text, flags) in enumerate(shape.texts):
            size_in = self.metrics.size_pt(flags, shape.text_sizes) / 72
            size_px = max(1, round(size_in * self.scale))
            em = size_px / size_in  # pixels to the inch at a whole size_px: breaks lines where layout did
            color = self.rgb(string_color(shape, i, _SLIDES) or Color(rgb=0))
            runs = self.metrics.run_fonts(text, flags, shape.text_sizes, shape.typeface, size_px, shape.lang)
            indent = indents[i]
            breaks = wrap and fr - fl > max(indent.first, indent.rest)
            pieces = [runs]
            if breaks:
                pieces = _wrap(runs, (fr - fl - indent.rest) * em, first=(fr - fl - indent.first) * em)
            for k, line_runs in enumerate(pieces):
                line_runs = _merged(line_runs)
                width = sum(run.length() for run in line_runs) / self.scale
                # From where a line's own space starts, a list's mark goes
                # before the first one's text, as part of that line.
                start = indent.left if k == 0 else indent.rest
                before_text = indent.first - indent.left if k == 0 else 0.0
                if "ljust" in flags:
                    x = fl + start + before_text
                elif "rjust" in flags:
                    x = fr - width
                else:
                    x = (fl + start + fr - before_text - width) / 2 + before_text
                ratio = self._baseline(text, flags, shape, size_px)
                before = split if i == first_below and k == 0 else 0.0
                lines.append(_TextLine(x, width, before, _LINE_PITCH * size_in, ratio * size_in, line_runs, color,
                                       center, string_link(shape, i, _SLIDES)))
                if k == 0 and indent.mark is not None:
                    mark = shape.text_marks[i]
                    run = self.metrics.mark_run(mark, indent.mark, text, flags, shape.typeface, size_px, shape.lang)
                    lines[-1].mark = (x - before_text, run or indent.mark)
        total = sum(line.before + line.pitch for line in lines)
        y = ft if anchor == "top" else fb - total if anchor == "bottom" else ft + ((fb - ft) - total) / 2
        for line in lines:
            y += line.before
            line.top = y
            y += line.pitch
        return lines

    def _baseline(self, text: str, flags: list[str], shape: Shape, size_px: int) -> float:
        """Where a line of `text` has its baseline, below its top, as a
        multiple of its size (_line_ratio()), in the fonts PowerPoint sets
        the line by (PilFontMetrics.line_faces())."""
        faces = self.metrics.line_faces(text, flags, shape.typeface, size_px, shape.lang)
        return _line_ratio([self._ratio(face) for face in faces])

    def _ratio(self, face: tuple[str, int]) -> float:
        if face not in self._ratios:
            self._ratios[face] = baseline_ratio(*face)
        return self._ratios[face]

    # -- lines ---------------------------------------------------------

    def line(self, shape: Shape) -> None:
        """A line, an arrow, a spline or an arc, with its arrowheads, and
        its labels."""
        if shape.closed and shape.fill is not None and shape.path is not None:
            # As pptx_writer fills it (issue #53): under the line.
            polygon = [self._px(self.tf.point(p)) for p in line_points(shape)]
            if len(polygon) > 2:
                mask = Image.new("L", self.canvas.size, 0)
                ImageDraw.Draw(mask).polygon(polygon, fill=_opacity(shape.fill))
                self.canvas.paste(self.rgb(shape.fill), mask=mask)
        if shape.sw >= 0 and shape.path is not None:
            points = [self._px(self.tf.point(p)) for p in line_points(shape)]
            points = [p for i, p in enumerate(points) if i == 0 or p != points[i - 1]]
            if len(points) > 1:
                self._line_with_heads(shape, points)
        # Each label in a text box of its own, as pptx_writer._add_line_text()
        # draws it: one line, top-anchored, no insets, aligned in the box;
        # an aligned line's turned about the box's center.
        draw = ImageDraw.Draw(self.canvas)
        angle = label_angle(shape)
        if shape.path is not None:
            reach = max(shape.sw / 2, _LINE_LINK_REACH)
            points = [self.tf.point(p) for p in line_points(shape)]
            self._link([(x + dx, y + dy) for x, y in points for dx in (-reach, reach) for dy in (-reach, reach)],
                       shape.link)
        for i, ((x0, y0, x1, y1), text, flags) in enumerate(_line_label_rects(shape)):
            label = Shape(kind="text", name=None, cx=0.0, cy=0.0, w=0.0, h=0.0, texts=[(text, flags)],
                          text_colors=[string_color(shape, i, _SLIDES)], text_links=[string_link(shape, i, _SLIDES)],
                          text_sizes=shape.text_sizes, typeface=shape.typeface, lang=shape.lang)
            corners = [self.tf.point(p) for p in _label_corners(shape, (x0, y0, x1, y1))]
            self._link(corners, shape.link or string_link(shape, i))
            w, h = x1 - x0, y1 - y0
            if not angle:
                left, top = self.tf.point((x0, y1))
                for line in self._layout_text(label, (left, top, left + w, top + h), wrap=False, anchor="top"):
                    line.draw(draw, self._px)
                continue
            # Drawn level in a tile of its own, centered on the box's center, then turned.
            half = math.hypot(w, h) / 2 + 2 * self.ss / self.scale
            size = max(1, math.ceil(2 * half * self.scale))
            tile = Image.new("RGBA", (size, size), (0, 0, 0, 0))
            left, top = size / 2 / self.scale - w / 2, size / 2 / self.scale - h / 2
            tile_draw = ImageDraw.Draw(tile)
            for line in self._layout_text(label, (left, top, left + w, top + h), wrap=False, anchor="top"):
                line.draw(tile_draw, self._px)
            tile = tile.rotate(angle, resample=Image.Resampling.BICUBIC, center=(size / 2, size / 2))
            cx, cy = self._px(self.tf.point(((x0 + x1) / 2, (y0 + y1) / 2)))
            self.canvas.paste(tile, (round(cx - size / 2), round(cy - size / 2)), tile)

    def _px(self, p: Point) -> Point:
        return (p[0] * self.scale, p[1] * self.scale)

    def _line_with_heads(self, shape: Shape, points: list[Point]) -> None:
        lw_in = max(shape.sw, 0.001)
        lw = lw_in * self.scale
        color = self.rgb(shape.color)
        draw = ImageDraw.Draw(self.canvas)
        base = max(lw_in, _ARROW_LEAST_BASE) * self.scale
        heads = []
        for (kind, size), end, before in zip(arrowheads(shape), (points[0], points[-1]), (points[1], points[-2])):
            if kind == "none":
                heads.append(None)
                continue
            dx, dy = end[0] - before[0], end[1] - before[1]
            norm = math.hypot(dx, dy) or 1.0
            u = (dx / norm, dy / norm)
            width, length = _OPEN_SCALE[size] if kind == "open" else (_ARROW_SCALE[size], _ARROW_SCALE[size])
            heads.append((kind, end, u, width * base, length * base))
        # The line stops inside its arrowheads, so that its square end
        # doesn't show past a tip.
        trimmed = list(points)
        for i, head in ((0, heads[0]), (-1, heads[1])):
            if head is None:
                continue
            kind, end, u, width, length = head
            back = {"triangle": length / 2, "stealth": length / 2, "open": _open_inset(width, length, lw)}.get(kind, 0.0)
            trimmed[i] = (end[0] - u[0] * back, end[1] - u[1] * back)
        if shape.closed:
            trimmed = trimmed + [trimmed[0]]
        self._stroke(draw, trimmed, False, lw_in, color, shape)
        for head in heads:
            if head is not None:
                _arrowhead(draw, *head, lw, color)

    def _stroke(self, draw: ImageDraw.ImageDraw, points: list[Point], closed: bool, lw_in: float,
                color: tuple[int, int, int], shape: Shape) -> None:
        """`points` stroked `lw_in` inches wide, dashed or dotted as
        `shape` is. The dashes start at the start, and along a closed
        outline run the other way round from it: PowerPoint's on two dashed
        rectangles fit that best (a line's run along it, checked)."""
        lw = max(1.0, lw_in * self.scale)
        pattern = _DASH if shape.dashed > 0 else _DOT if shape.dotted > 0 else None
        if closed and len(points) > 2:
            ring = [points[0], *points[:0:-1], points[0]]
            points = ring if pattern is not None else ring + [ring[1]]  # the last corner joined too
        pieces = [points] if pattern is None else _dashes(points, pattern[0] * lw, pattern[1] * lw)
        for piece in pieces:
            if len(piece) > 1:
                draw.line(piece, fill=color, width=max(1, round(lw)), joint="curve")

    # -- images --------------------------------------------------------

    def image(self, shape: Shape) -> None:
        left, top, w, h = self.tf.rect(shape)
        size = (max(1, round(w * self.scale)), max(1, round(h * self.scale)))
        assert shape.image_path is not None
        if shape.image_path.lower().endswith(".svg"):
            png = subprocess.run([_rsvg_convert_path(), "--format=png", f"--width={size[0]}", f"--height={size[1]}",
                                  shape.image_path], capture_output=True, check=True).stdout
            picture = Image.open(io.BytesIO(png))
        else:
            picture = Image.open(shape.image_path)
        picture = picture.convert("RGBA").resize(size, Image.Resampling.LANCZOS)
        at = (round(left * self.scale), round(top * self.scale))
        self.canvas.paste(picture, at, picture)
        self._link([(left, top), (left + w, top + h)], shape.link)
        if shape.texts:
            # As pptx_writer._add_image_shape() sets it: a text box over the
            # picture, middle-anchored, no insets.
            lines = self._layout_text(shape, (left, top, left + w, top + h), wrap=not shape.fit)
            draw = ImageDraw.Draw(self.canvas)
            for line in lines:
                line.draw(draw, self._px)
                if shape.link is None:
                    self._link(line.box(), line.link)


class _TextLine:
    """A line of text, in inches: its left edge and width, the space
    before it (a paragraph's), its height (_LINE_PITCH times its size)
    and its baseline below its top (fonts.baseline_ratio()), its runs
    (FontRun) and color; the middle of the frame it's set in; and where
    it links to, if anywhere (issue #91), which underlines it. `top` is
    set once all of a frame's lines are known, and `mark` for a list's
    item: the mark's left edge, and its run or, with its font not
    installed, the bullet's kind."""

    def __init__(self, x: float, width: float, before: float, pitch: float, baseline: float, runs,
                 color: tuple[int, int, int], frame_center: Point, link: str | None = None):
        self.x, self.width, self.before, self.pitch, self.baseline = x, width, before, pitch, baseline
        self.runs, self.color, self.frame_center, self.link = runs, color, frame_center, link
        self.top = 0.0
        self.mark: tuple[float, FontRun | str] | None = None

    def corners(self) -> list[Point]:
        left = self.x if self.mark is None else min(self.x, self.mark[0])
        return [(left, self.top), (self.x + self.width, self.top + self.pitch)]

    def box(self) -> list[Point]:
        """Its four corners, as a link's target."""
        x0, y0, x1, y1 = self.x, self.top, self.x + self.width, self.top + self.pitch
        return [(x0, y0), (x1, y0), (x0, y1), (x1, y1)]

    def draw(self, draw: ImageDraw.ImageDraw, px) -> None:
        if self.mark is not None:
            left, mark = self.mark
            at = px((left, self.top + self.baseline))
            if isinstance(mark, str):
                right, _ = px((left + self.pitch / _LINE_PITCH, self.top))
                _draw_bullet(draw, at, mark, (right - at[0]) * _BULLETS[mark][2] / 100, self.color)
            else:
                _draw_run(draw, at, mark, self.color, round(mark.font.size * _EMBOLDEN / 2) if mark.embolden else 0)
        x, y = px((self.x, self.top + self.baseline))
        for run in self.runs:
            # A bold with no bold face, emboldened as PowerPoint does it:
            # thicker to the right, as wide as it was.
            grow = round(run.font.size * _EMBOLDEN / 2) if run.embolden else 0
            _draw_run(draw, (x, y), run, self.color, grow)
            x += run.length()
        if self.link is not None and self.width > 0:
            size = self.pitch / _LINE_PITCH
            top = self.top + self.baseline + _UNDERLINE_BELOW * size
            x0, y0 = px((self.x, top))
            x1, y1 = px((self.x + self.width, top + _UNDERLINE_THICKNESS * size))
            draw.rectangle((x0, y0, x1, max(y0, y1 - 1)), fill=self.color)


class _TextColumn:
    """A column of vertical text (Shape.vertical), in inches: its left
    edge (`x`, set once all of a frame's columns are known), its top and
    length, its width (a line's height) and where a turned run's baseline
    is across it, from its right edge; its runs and color; and the middle
    of the frame it's set in."""

    def __init__(self, top: float, length: float, pitch: float, baseline: float, runs: list[FontRun],
                 color: tuple[int, int, int], frame_center: Point, link: str | None = None):
        self.x, self.top, self.length, self.pitch, self.baseline = 0.0, top, length, pitch, baseline
        self.runs, self.color, self.frame_center, self.link = runs, color, frame_center, link

    def corners(self) -> list[Point]:
        return [(self.x, self.top), (self.x + self.pitch, self.top + self.length)]

    def box(self) -> list[Point]:
        """Its four corners, as a link's target."""
        x0, y0, x1, y1 = self.x, self.top, self.x + self.pitch, self.top + self.length
        return [(x0, y0), (x1, y0), (x0, y1), (x1, y1)]

    def draw(self, draw: ImageDraw.ImageDraw, px) -> None:
        image = draw._image
        left, y = px((self.x, self.top))
        right, _ = px((self.x + self.pitch, self.top))
        middle = (left + right) / 2
        for run in self.runs:
            grow = round(run.font.size * _EMBOLDEN / 2) if run.embolden else 0
            if _is_east_asian(run.text[0]):
                # Upright, a character under the last, in their vertical forms.
                advances = run.vertical_advances() or [run.column_length(ch) for ch in run.text]
                at = y
                for ch, advance in zip(run.text, advances):
                    _draw_upright(draw, (middle, at), ch, run, self.color, grow)
                    at += advance
            else:
                # Turned a quarter clockwise: the line's top to the column's right.
                width = run.length()
                tile = Image.new("RGBA", (math.ceil(width) + 2 * grow + 2, max(1, round(right - left))), (0, 0, 0, 0))
                baseline = self.baseline / self.pitch * tile.height
                _draw_run(ImageDraw.Draw(tile), (0, baseline), run, self.color + (255,), grow)
                turned = tile.rotate(-90, expand=True)
                image.paste(turned, (round(left), round(y)), turned)
            y += run.column_length()
        if self.link is not None and self.length > 0:
            # A hyperlink's underline, on the column's right (checked).
            size = self.pitch / _LINE_PITCH
            right = self.x + self.pitch - _UNDERLINE_INSET * size
            x1, y0 = px((right, self.top))
            x0, y1 = px((right - _UNDERLINE_THICKNESS * size, self.top + self.length))
            draw.rectangle((x0, y0, max(x0, x1 - 1), y1), fill=self.color)


def _line_ratio(ratios: list[float]) -> float:
    """Where PowerPoint sets the baseline of a line, below its top, as a
    multiple of its size, in fonts whose own are `ratios`
    (fonts.baseline_ratio()): each font's line, _LINE_PITCH times the
    size, split at its baseline, laid over the others' at the baseline,
    and the whole scaled back to _LINE_PITCH (issue #51, checked with
    Calibri or Arial and MS PGothic, Meiryo, Yu Gothic or BIZ UDPGothic,
    to within half a hundredth). One font's own, for one; 0.96 for
    Pillow's own font."""
    if not ratios:
        return 0.96
    above, below = max(ratios), max(_LINE_PITCH - ratio for ratio in ratios)
    return _LINE_PITCH * above / (above + below)


def _column_advance(run: FontRun, text: str | None = None) -> float:
    """How far `text` (the run's own, unless given) advances down a column
    of vertical text, in its font's pixels (FontRun.column_length())."""
    return run.column_length(text)


def _merged(runs: list[FontRun]) -> list[FontRun]:
    """`runs` with each joined to the one before it in the same font, as
    a line's pieces are after _wrap(): so that the kerning between them
    counts."""
    out: list[FontRun] = []
    for run in runs:
        if out and out[-1][1:] == run[1:]:
            out[-1] = out[-1]._replace(text=out[-1].text + run.text)
        else:
            out.append(run)
    return out


def _draw_run(draw: ImageDraw.ImageDraw, xy: tuple[float, float], run: FontRun, fill, grow: int) -> None:
    """Draw `run` with the left end of its baseline at `xy`, each character
    where PowerPoint sets it (FontRun.advances()), or where Pillow sets it,
    the whole at once; emboldened by `grow` pixels."""
    x, y = xy
    advances = run.advances()
    if advances is None:
        draw.text((x + grow, y), run.text, font=run.font, fill=fill, anchor="ls", stroke_width=grow, stroke_fill=fill)
        return
    for ch, advance in zip(run.text, advances):
        if not ch.isspace():
            draw.text((x + grow, y), ch, font=run.font, fill=fill, anchor="ls", stroke_width=grow, stroke_fill=fill)
        x += advance


def _draw_bullet(draw: ImageDraw.ImageDraw, xy: tuple[float, float], kind: str, size: float, fill) -> None:
    """A stand-in for a list's bullet whose font (Wingdings, say) isn't
    installed: much the same, where the font has it, `size` pixels to the
    em, its line's baseline from `xy`."""
    def at(*points: Point) -> list[Point]:  # in ems, y up
        return [(xy[0] + x * size, xy[1] - y * size) for x, y in points]

    thin = max(1, round(size * 0.06))
    if kind == "":
        draw.ellipse(at((0.08, 0.65), (0.66, 0.07)), fill=fill)
    elif kind == "circle":
        draw.ellipse(at((0.08, 0.72), (0.8, 0.0)), outline=fill, width=thin)
    elif kind == "square":
        draw.rectangle(at((0.08, 0.65), (0.66, 0.07)), fill=fill)
    elif kind == "box":
        draw.rectangle(at((0.08, 0.72), (0.8, 0.0)), outline=fill, width=thin)
    elif kind == "diamond":
        for x, y in ((0.4, 0.55), (0.4, 0.15), (0.2, 0.35), (0.6, 0.35)):
            draw.polygon(at((x, y + 0.14), (x + 0.14, y), (x, y - 0.14), (x - 0.14, y)), fill=fill)
    elif kind == "arrow":
        draw.polygon(at((0.05, 0.65), (0.75, 0.35), (0.05, 0.05), (0.25, 0.35)), fill=fill)
    else:
        draw.line(at((0.08, 0.3), (0.28, 0.06), (0.7, 0.7)), fill=fill, width=max(1, round(size * 0.1)))


def _draw_upright(draw: ImageDraw.ImageDraw, xy: tuple[float, float], text: str, run: FontRun, fill,
                  grow: int) -> None:
    """Draw `text`, East Asian, upright in a column from `xy`, the middle
    of its top, in its vertical forms -- which only raqm can draw; without
    it, as it is set horizontally."""
    try:
        draw.text(xy, text, font=run.font, fill=fill, direction="ttb", anchor="mt", stroke_width=grow,
                  stroke_fill=fill)
    except (KeyError, ValueError, OSError, TypeError):
        draw.text(xy, text, font=run.font, fill=fill, anchor="mt", stroke_width=grow, stroke_fill=fill)


def _pixels(inches: float, dpi: int) -> int:
    """A slide side in pixels as pptx_to_png.ps1 has PowerPoint export it:
    the side in whole EMU, as the deck has it, rounded to PowerPoint's own
    576ths of an inch, then to the pixel (checked: a side of 457.4998
    pixels comes out 458, one of 2294.61 2294)."""
    return max(1, round(round(int(inches * 914400) / 1587.5) * dpi / 576))


def _shade(rgb: tuple[int, int, int], mode: str) -> tuple[int, int, int]:
    f = _SHADES.get(mode, 0.0)
    if f > 0:
        return tuple(round(c + f * (255 - c)) for c in rgb)
    return tuple(round(c * (1 + f)) for c in rgb)


def _opacity(color: Color) -> int:
    """`color`'s alpha, 255 for one not `transparent` (issue #119)."""
    return round((1.0 - color.transparency) * 255)


def _fill(tile: Image.Image, subpaths: list[list[Point]], rgb: tuple[int, int, int], alpha: int = 255) -> None:
    """Fill `subpaths` on `tile`, even-odd: a donut's hole stays empty. A
    transparent fill is blended with what a path before it filled, as
    PowerPoint does it (checked: a smiley's eyes over its face)."""
    subpaths = [points for points in subpaths if len(points) > 2]
    if not subpaths:
        return
    if alpha < 255:
        layer = Image.new("RGBA", tile.size, rgb + (0,))
        _fill(layer, subpaths, rgb)
        layer.putalpha(layer.getchannel("A").point(lambda a: round(a * alpha / 255)))
        tile.alpha_composite(layer)
        return
    if len(subpaths) == 1:
        ImageDraw.Draw(tile).polygon(subpaths[0], fill=rgb + (255,))
        return
    mask = Image.new("L", tile.size, 0)
    for points in subpaths:
        one = Image.new("L", tile.size, 0)
        ImageDraw.Draw(one).polygon(points, fill=255)
        mask = ImageChops.difference(mask, one)
    tile.paste(rgb + (255,), mask=mask)


def _dashes(points: list[Point], on: float, off: float) -> list[list[Point]]:
    """The dashes along `points`, `on` long with `off` between them."""
    pieces: list[list[Point]] = []
    current: list[Point] = [points[0]]
    drawing, left = True, on
    for a, b in zip(points, points[1:]):
        seg = math.dist(a, b)
        pos = 0.0
        while seg - pos > left:
            pos += left
            t = pos / seg
            p = (a[0] + (b[0] - a[0]) * t, a[1] + (b[1] - a[1]) * t)
            if drawing:
                current.append(p)
                pieces.append(current)
            else:
                current = [p]
            drawing = not drawing
            left = on if drawing else off
        left -= seg - pos
        if drawing:
            current.append(b)
    if drawing and len(current) > 1:
        pieces.append(current)
    return pieces


def _open_inset(width: float, length: float, lw: float) -> float:
    """How far back from its tip an open arrowhead's arms' centerlines
    meet, so that their outer edges meet at the tip."""
    half_angle = math.atan2(width / 2, length)
    return lw / 2 / max(math.sin(half_angle), 1e-6)


def _arrowhead(draw: ImageDraw.ImageDraw, kind: str, end: Point, u: Point, width: float, length: float,
               lw: float, color: tuple[int, int, int]) -> None:
    """An arrowhead at `end`, pointing along `u`, as PowerPoint draws its
    line ends: a triangle's, a stealth's and an open one's tip at the end,
    a diamond and an oval centered on it."""
    n = (-u[1], u[0])

    def at(along: float, across: float) -> Point:
        return (end[0] + u[0] * along + n[0] * across, end[1] + u[1] * along + n[1] * across)

    if kind == "triangle":
        draw.polygon([at(0, 0), at(-length, width / 2), at(-length, -width / 2)], fill=color)
    elif kind == "stealth":
        draw.polygon([at(0, 0), at(-length, width / 2), at(-length * _STEALTH_NOTCH, 0), at(-length, -width / 2)],
                     fill=color)
    elif kind == "diamond":
        draw.polygon([at(length / 2, 0), at(0, width / 2), at(-length / 2, 0), at(0, -width / 2)], fill=color)
    elif kind == "oval":
        points = [at(length / 2 * math.cos(a), width / 2 * math.sin(a)) for a in
                  (2 * math.pi * k / 48 for k in range(48))]
        draw.polygon(points, fill=color)
    elif kind == "open":
        # A V `width` wide and `length` long, its arms stroked the line's
        # width along it and rounded at their ends, set back from the tip
        # so that their outer edges meet there; their inner edges meet as
        # far again behind the V's point.
        inset = _open_inset(width, length, lw)
        r = math.hypot(width / 2, length)
        ends, outer, inner = [], [], []
        for side in (1, -1):
            # Across the arm, toward the tip and away from the line.
            p_along, p_across = width / 2 / r * lw / 2, side * length / r * lw / 2
            e_along, e_across = -inset - length, side * width / 2
            ends.append(at(e_along, e_across))
            outer.append(at(e_along + p_along, e_across + p_across))
            inner.append(at(e_along - p_along, e_across - p_across))
        draw.polygon([at(0, 0), outer[0], inner[0], at(-2 * inset, 0), inner[1], outer[1]], fill=color)
        for x, y in ends:
            draw.ellipse([x - lw / 2, y - lw / 2, x + lw / 2, y + lw / 2], fill=color)
