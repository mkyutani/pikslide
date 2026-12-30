"""Tests for pikslide.pptx_writer: rendering a resolved layout to PowerPoint."""

from __future__ import annotations

import pathlib
import re
import zipfile

import pptx
import pytest
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.dml import MSO_FILL_TYPE, MSO_THEME_COLOR
from pptx.enum.shapes import MSO_SHAPE, MSO_SHAPE_TYPE, PP_PLACEHOLDER
from pptx.enum.text import PP_ALIGN
from pptx.oxml.ns import qn
from pptx.util import Inches

from pikslide.fonts import FontIndex
from pikslide.pik import ast, parse
from pikslide.pik.layout import LayoutError
from pikslide.pik.layout import flatten_shapes
from pikslide.pptx_writer import (
    PilFontMetrics, _content_bbox, _text_rects, object_list, resolve_for_pptx, write_pptx,
)

FIXTURES_DIR = pathlib.Path(__file__).parent / "fixtures" / "examples"
EXAMPLE_FILES = sorted(FIXTURES_DIR.glob("*.pik"))


def render(text: str, tmp_path: pathlib.Path, name: str = "out.pptx") -> Presentation:
    # Uses resolve_for_pptx() (real font-metrics-based "fit" sizing), the
    # same path the CLI takes, so these tests exercise it too. base_dir
    # defaults to tmp_path itself, so an `image "x.png"` resolves against
    # whatever the test already wrote there.
    result = resolve_for_pptx(parse(text), base_dir=str(tmp_path))
    out = tmp_path / name
    write_pptx(result, str(out))
    return Presentation(str(out))


@pytest.mark.parametrize("path", EXAMPLE_FILES, ids=lambda p: p.name)
def test_official_example_renders_without_error(path: pathlib.Path, tmp_path: pathlib.Path):
    prs = render(path.read_text(encoding="utf-8"), tmp_path, path.stem + ".pptx")
    assert len(prs.slides) == 1


def test_box_becomes_a_shape_with_text(tmp_path: pathlib.Path):
    prs = render('box "Hello"\n', tmp_path)
    slide = prs.slides[0]
    assert len(slide.shapes) == 1
    shape = slide.shapes[0]
    assert shape.text_frame.text == "Hello"


def test_two_point_arrow_becomes_a_connector(tmp_path: pathlib.Path):
    prs = render("arrow right\n", tmp_path)
    slide = prs.slides[0]
    assert len(slide.shapes) == 1
    assert slide.shapes[0].shape_type == MSO_SHAPE_TYPE.LINE


def test_arrow_labels_render_as_textboxes_above_and_below(tmp_path: pathlib.Path):
    # A connector shape has no text_frame of its own in python-pptx, so an
    # arrow's text must show up as separate floating textboxes -- and two
    # un-flagged texts split above/below the line (assign_text_slots()).
    prs = render('arrow "Top" "Bottom" right\n', tmp_path)
    slide = prs.slides[0]
    textboxes = [s for s in slide.shapes if s.shape_type == MSO_SHAPE_TYPE.TEXT_BOX]
    assert {tb.text_frame.text for tb in textboxes} == {"Top", "Bottom"}
    top_box = next(tb for tb in textboxes if tb.text_frame.text == "Top")
    bottom_box = next(tb for tb in textboxes if tb.text_frame.text == "Bottom")
    # slide y grows downward, so the "above the line" label has the smaller top.
    assert top_box.top < bottom_box.top


@pytest.mark.parametrize(("just", "align"), [("ljust", PP_ALIGN.LEFT), ("rjust", PP_ALIGN.RIGHT), ("", PP_ALIGN.CENTER)])
def test_arrow_labels_line_up_with_each_other(tmp_path: pathlib.Path, just: str, align: PP_ALIGN):
    # A line's labels are separate textboxes, so they share one box width
    # and align within it: centered on the line, or with ljust (rjust)
    # starting (ending) `margin` in from its left (right) end.
    prs = render(f'arrow "a" above "a much longer line" below {just} right 2\n', tmp_path)
    slide = prs.slides[0]
    line = next(s for s in slide.shapes if s.shape_type == MSO_SHAPE_TYPE.LINE)
    boxes = [s for s in slide.shapes if s.shape_type == MSO_SHAPE_TYPE.TEXT_BOX]
    assert len(boxes) == 2
    assert boxes[0].left == boxes[1].left and boxes[0].width == boxes[1].width
    assert all(b.text_frame.paragraphs[0].alignment == align for b in boxes)
    if just == "ljust":
        assert boxes[0].left == pytest.approx(line.left + Inches(0.1), abs=2)
    elif just == "rjust":
        assert boxes[0].left + boxes[0].width == pytest.approx(line.left + line.width - Inches(0.1), abs=2)
    else:
        assert boxes[0].left + boxes[0].width / 2 == pytest.approx(line.left + line.width / 2, abs=2)


def test_text_ljust_puts_its_left_edge_at_the_point(tmp_path: pathlib.Path):
    # `text ... ljust at P`: the frame's left edge at P (rjust: right edge
    # at P), the strings `margin` in from it; checked against a dot at P.
    prs = render('dot at (1, 0)\ntext "a" "bb" ljust at (1, 0)\ntext "c" rjust at (1, 1)\n', tmp_path)
    dot, left, right = prs.slides[0].shapes
    x = dot.left + dot.width / 2
    assert left.left == pytest.approx(x, abs=2)
    assert left.text_frame.margin_left == Inches(0.1)
    assert all(p.alignment == PP_ALIGN.LEFT for p in left.text_frame.paragraphs)
    assert right.left + right.width == pytest.approx(x, abs=2)
    assert right.text_frame.paragraphs[0].alignment == PP_ALIGN.RIGHT


def test_string_color_and_stroke_color_are_separate(tmp_path: pathlib.Path):
    # `color` colors only the string before it; `stroke` only the outline.
    prs = render('box "a" color red "b" stroke blue\n', tmp_path)
    shape = prs.slides[0].shapes[0]
    a, b = (p.runs[0] for p in shape.text_frame.paragraphs)
    assert a.font.color.rgb == RGBColor(0xFF, 0x00, 0x00)
    assert b.font.color.theme_color == MSO_THEME_COLOR.TEXT_1
    assert shape.line.color.rgb == RGBColor(0x00, 0x00, 0xFF)


def test_text_and_lines_are_the_themes_text_color_by_default(tmp_path: pathlib.Path):
    # tx1, not a fixed black: a template's text color, and a theme changed afterwards, color them.
    prs = render('box "a"\narrow "b" above\n', tmp_path)
    box, arrow, label = prs.slides[0].shapes
    for run in (box.text_frame.paragraphs[0].runs[0], label.text_frame.paragraphs[0].runs[0]):
        assert run.font.color.theme_color == MSO_THEME_COLOR.TEXT_1
    for line in (box.line, arrow.line):
        assert line.color.theme_color == MSO_THEME_COLOR.TEXT_1


def test_color_and_stroke_variables_set_separate_defaults(tmp_path: pathlib.Path):
    prs = render('color = red\nstroke = blue\nbox "a"\n', tmp_path)
    shape = prs.slides[0].shapes[0]
    assert shape.text_frame.paragraphs[0].runs[0].font.color.rgb == RGBColor(0xFF, 0x00, 0x00)
    assert shape.line.color.rgb == RGBColor(0x00, 0x00, 0xFF)


def test_above_and_below_text_clear_a_line_through_its_anchor(tmp_path: pathlib.Path):
    # Issue #4: `text "x" above at P` is middle-anchored in an area cut
    # short at the bottom, so its middle sits above P (the arrow's y), and
    # `below` the mirror image -- not both centered on the line.
    prs = render(
        'A: box at (0, 0)\nB: box at (3, 0)\narrow from A.e to B.w\n'
        'text "up" above at (1.5, 0)\ntext "down" below at (1.5, 0)\n',
        tmp_path,
    )
    slide = prs.slides[0]
    line_y = next(s for s in slide.shapes if s.shape_type == MSO_SHAPE_TYPE.LINE).top

    def text_middle(label):
        shape = next(s for s in slide.shapes if s.has_text_frame and s.text_frame.text == label)
        tf = shape.text_frame
        return shape.top + tf.margin_top + (shape.height - tf.margin_top - tf.margin_bottom) / 2

    # slide y grows downward.
    assert text_middle("up") < line_y < text_middle("down")
    assert line_y - text_middle("up") == pytest.approx(text_middle("down") - line_y, abs=2)


def test_explicit_above_below_split_opens_space_but_two_plain_lines_dont(tmp_path: pathlib.Path):
    prs = render('text "up" above "down" below\nbox "one" "two" at (0, -1)\n', tmp_path)
    split, plain = prs.slides[0].shapes
    assert split.text_frame.paragraphs[1].space_before > 0
    assert plain.text_frame.paragraphs[1].space_before is None


def test_rounded_box_gets_rounded_rectangle_with_scaled_corner(tmp_path: pathlib.Path):
    prs = render("box rad 0.1 width 1 height 1\n", tmp_path)
    shape = prs.slides[0].shapes[0]
    assert shape.adjustments[0] == pytest.approx(0.1, abs=0.01)


def test_multipoint_line_becomes_a_freeform(tmp_path: pathlib.Path):
    prs = render("line right 1 then up 1\n", tmp_path)
    slide = prs.slides[0]
    assert len(slide.shapes) == 1
    assert slide.shapes[0].shape_type == MSO_SHAPE_TYPE.FREEFORM


def test_arc_becomes_a_freeform_with_one_curve(tmp_path: pathlib.Path):
    # A bare arc's quadratic control point is the corner it turns at, the
    # bottom right of its box (y down); written as a cubic, its control
    # points are two thirds of the way there from its start (bottom left)
    # and from its end (top right).
    prs = render("arc rad 1 ->\n", tmp_path)
    [shape] = prs.slides[0].shapes
    assert shape.shape_type == MSO_SHAPE_TYPE.FREEFORM
    assert (shape.width, shape.height) == (Inches(1), Inches(1))
    [path] = shape._element.spPr.find(qn("a:custGeom")).find(qn("a:pathLst"))
    assert [el.tag for el in path] == [qn("a:moveTo"), qn("a:cubicBezTo")]
    points = [(int(pt.get("x")), int(pt.get("y"))) for el in path for pt in el]
    one, two_thirds = int(Inches(1)), int(Inches(2 / 3))
    expected = [(0, one), (two_thirds, one), (one, two_thirds), (one, 0)]
    assert points == [pytest.approx(p, abs=2) for p in expected]
    assert shape.line._get_or_add_ln().find(qn("a:tailEnd")).get("type") == "triangle"


@pytest.mark.parametrize("close", ["", " close"])
def test_spline_becomes_a_freeform_of_curves_through_its_points(tmp_path: pathlib.Path, close: str):
    # Issue #41: a curve through each point, as PowerPoint's Curve draws one,
    # so that a person can move each point (Edit Points); closed if it is.
    prs = render(f"spline from (0, 0) right 1 then up 1 then left 1{close} ->\n", tmp_path)
    [shape] = prs.slides[0].shapes
    assert shape.shape_type == MSO_SHAPE_TYPE.FREEFORM
    [path] = shape._element.spPr.find(qn("a:custGeom")).find(qn("a:pathLst"))
    curves = 4 if close else 3
    assert [el.tag for el in path] == [qn("a:moveTo")] + [qn("a:cubicBezTo")] * curves + [qn("a:close")] * bool(close)
    # Each curve ends at the next point (y down, from the frame's top left).
    left, top = shape.left, shape.top
    ends = [(int(el[-1].get("x")) + left, int(el[-1].get("y")) + top) for el in path if len(el)]
    one = int(Inches(1))
    corners = [(0, one), (one, one), (one, 0), (0, 0), (0, one)][: curves + 1]
    origin = (ends[0][0] - corners[0][0], ends[0][1] - corners[0][1])
    assert ends == [pytest.approx((x + origin[0], y + origin[1]), abs=2) for x, y in corners]
    assert shape.line._get_or_add_ln().find(qn("a:tailEnd")).get("type") == "triangle"


@pytest.mark.parametrize("src, filled", [
    ("line right 1 then up 1 then left 1 close fill red", True),
    ("spline right 1 then up 1 then left 1 close fill red", True),
    ("line right 1 then up 1 then left 1 close", False),
])
def test_a_closed_line_is_filled(tmp_path: pathlib.Path, src: str, filled: bool):
    # Issue #53: as any closed shape is.
    [shape] = render(src + "\n", tmp_path).slides[0].shapes
    sp_pr = shape._element.spPr
    assert (sp_pr.find(qn("a:solidFill")) is not None, sp_pr.find(qn("a:noFill")) is not None) == (filled, not filled)
    if filled:
        assert shape.fill.fore_color.rgb == RGBColor(0xFF, 0, 0)


def test_arrowheads_are_written_as_powerpoints_line_ends(tmp_path: pathlib.Path):
    # issue #36: open is OOXML's arrow; a size is both the width and the length
    src = "line right start diamond end open large\narrow right then down start oval small\narc end stealth\n"
    prs = render(src, tmp_path)
    ends = []
    for shape in prs.slides[0].shapes:
        ln = shape.line._get_or_add_ln()
        ends.append([dict(ln.find(qn(tag)).attrib) for tag in ("a:headEnd", "a:tailEnd")])
    assert ends == [
        [{"type": "diamond"}, {"type": "arrow", "w": "lg", "len": "lg"}],
        [{"type": "oval", "w": "sm", "len": "sm"}, {"type": "triangle"}],
        [{"type": "none"}, {"type": "stealth"}],
    ]


def test_slide_size_matches_diagram_bbox_plus_margin(tmp_path: pathlib.Path):
    result = resolve_for_pptx(parse("box\n"))
    out = tmp_path / "sized.pptx"
    write_pptx(result, str(out), margin=0.5)
    prs = Presentation(str(out))
    x0, y0, x1, y1 = result.bbox
    assert prs.slide_width.inches == pytest.approx((x1 - x0) + 1.0, abs=0.01)
    assert prs.slide_height.inches == pytest.approx((y1 - y0) + 1.0, abs=0.01)


def test_fill_color_is_applied(tmp_path: pathlib.Path):
    # A color name is an ordinary lowercase variable, defined by the
    # prelude (docs/spec.md SS2, SS3.7) -- not a capitalized PLACENAME.
    prs = render("box fill red\n", tmp_path)
    shape = prs.slides[0].shapes[0]
    assert shape.fill.fore_color.rgb == RGBColor(0xFF, 0x00, 0x00)


def test_invis_object_has_no_outline(tmp_path: pathlib.Path):
    prs = render("box stroke invis\n", tmp_path)
    shape = prs.slides[0].shapes[0]
    assert shape.line.fill.type == MSO_FILL_TYPE.BACKGROUND


def test_theme_color_is_emitted_as_schemeclr_not_resolved_rgb(tmp_path: pathlib.Path):
    # docs/spec.md SS3.3: emitted as schemeClr, never as resolved RGB, so
    # swapping the theme restyles the diagram.
    prs = render('box fill accent1 lighter 40%\n', tmp_path)
    shape = prs.slides[0].shapes[0]
    fore = shape.fill.fore_color
    assert fore.theme_color == MSO_THEME_COLOR.ACCENT_1
    assert fore.brightness == pytest.approx(0.4)


def test_no_fill_leaves_the_shape_transparent(tmp_path: pathlib.Path):
    # The prelude's own default (`fill = none`, docs/spec.md SS3.7).
    prs = render('box "hi"\n', tmp_path)
    shape = prs.slides[0].shapes[0]
    assert shape.fill.type == MSO_FILL_TYPE.BACKGROUND


def test_text_size_flag_selects_the_large_point_size(tmp_path: pathlib.Path):
    prs = render('box "small" small\nbox "large" large\n', tmp_path)
    small_run = prs.slides[0].shapes[0].text_frame.paragraphs[0].runs[0]
    large_run = prs.slides[0].shapes[1].text_frame.paragraphs[0].runs[0]
    assert small_run.font.size.pt == pytest.approx(9.0)
    assert large_run.font.size.pt == pytest.approx(12.0)


def test_overriding_medium_changes_the_default_text_size(tmp_path: pathlib.Path):
    prs = render('medium = 14pt\nbox "hi"\n', tmp_path)
    run = prs.slides[0].shapes[0].text_frame.paragraphs[0].runs[0]
    assert run.font.size.pt == pytest.approx(14.0)


def test_a_mid_document_override_does_not_retroactively_resize_earlier_text(tmp_path: pathlib.Path):
    # docs/spec.md SS3.3, ext -- checked as the actual bug this was
    # before Shape.text_sizes existed: both ended up at 20pt.
    prs = render('box "a" small\nsmall = 20pt\nbox "b" small\n', tmp_path)
    a_run = prs.slides[0].shapes[0].text_frame.paragraphs[0].runs[0]
    b_run = prs.slides[0].shapes[1].text_frame.paragraphs[0].runs[0]
    assert a_run.font.size.pt == pytest.approx(9.0)
    assert b_run.font.size.pt == pytest.approx(20.0)


def test_a_mid_document_typeface_override_does_not_retroactively_change_earlier_text(tmp_path: pathlib.Path):
    prs = render('box "a"\ntypeface = "Georgia"\nbox "b"\n', tmp_path)
    a_run = prs.slides[0].shapes[0].text_frame.paragraphs[0].runs[0]
    b_run = prs.slides[0].shapes[1].text_frame.paragraphs[0].runs[0]
    assert a_run.font.name == "+mn-lt"
    assert b_run.font.name == "Georgia"


def test_fit_sizing_tracks_a_medium_override_at_render_time_too(tmp_path: pathlib.Path):
    # Same fix, checked through the real PilFontMetrics-backed render()
    # path (tests/test_layout.py's equivalent test uses a stub metrics
    # instead, to isolate the mechanism from font-file availability).
    small = render('box "Wide Wide Wide Text" fit\n', tmp_path, name="small.pptx").slides[0].shapes[0]
    big = render('medium = 30pt\nbox "Wide Wide Wide Text" fit\n', tmp_path, name="big.pptx").slides[0].shapes[0]
    assert big.width.inches > small.width.inches
    assert big.height.inches > small.height.inches


def test_fit_height_is_powerpoints_line_pitch_per_line(tmp_path: pathlib.Path):
    # Issue #10: PowerPoint sets lines 1.2 times the text size apart, so
    # four lines at 12 pt need 4 x 14.4 pt, plus `vmargin` above and below.
    shape = render('box "a" large "b" large "c" large "d" large fit\n', tmp_path).slides[0].shapes[0]
    line = 1.2 * 12 / 72
    assert shape.height.inches == pytest.approx(4 * line + 2 * 0.05, abs=1e-4)


def test_every_paragraph_is_single_spaced(tmp_path: pathlib.Path):
    # What fit's line height assumes, set explicitly so a template's own
    # default spacing can't change it: object text, line labels and an
    # image's caption alike.
    from PIL import Image

    Image.new("RGB", (40, 20)).save(tmp_path / "x.png")
    prs = render('box "a" "b"\narrow "label"\nimage "x.png" "caption"\n', tmp_path)
    paragraphs = [p for s in prs.slides[0].shapes if s.has_text_frame for p in s.text_frame.paragraphs]
    assert len(paragraphs) == 4
    assert all(p.line_spacing == 1.0 for p in paragraphs)


# ---------------------------------------------------------------------------
# Fonts (docs/spec.md SS3.3): symbolic theme references by default, `major`,
# `typeface` -- checked, as elsewhere, against what's actually saved to disk
# (not just what's readable back in memory before saving).
# ---------------------------------------------------------------------------


def _ea_typeface(run) -> str | None:
    ea = run.font._rPr.find(qn("a:ea"))
    return ea.get("typeface") if ea is not None else None


def test_default_font_is_the_symbolic_minor_theme_reference(tmp_path: pathlib.Path):
    prs = render('box "hi"\n', tmp_path)
    run = prs.slides[0].shapes[0].text_frame.paragraphs[0].runs[0]
    assert run.font.name == "+mn-lt"
    assert _ea_typeface(run) == "+mn-ea"


def test_major_flag_selects_the_major_theme_reference(tmp_path: pathlib.Path):
    prs = render('box "Heading" major\n', tmp_path)
    run = prs.slides[0].shapes[0].text_frame.paragraphs[0].runs[0]
    assert run.font.name == "+mj-lt"
    assert _ea_typeface(run) == "+mj-ea"


def test_typeface_variable_overrides_with_a_literal_family(tmp_path: pathlib.Path):
    prs = render('typeface = "Comic Sans MS"\nbox "hi" major\n', tmp_path)
    run = prs.slides[0].shapes[0].text_frame.paragraphs[0].runs[0]
    # Overrides both slots, and applies regardless of `major` (docs/spec.md
    # SS3.3: "a specific family" -- one value for everything, not a
    # major/minor pair of its own).
    assert run.font.name == "Comic Sans MS"
    assert _ea_typeface(run) == "Comic Sans MS"


def test_typeface_must_be_a_string(tmp_path: pathlib.Path):
    with pytest.raises(LayoutError):
        resolve_for_pptx(parse("typeface = 5\nbox\n"))


def test_line_label_and_image_caption_also_get_the_theme_font(tmp_path: pathlib.Path):
    # _add_line_text() and _add_image_shape() build runs independently of
    # _apply_text() -- checked separately, since nothing shares that code path.
    _make_image(tmp_path)
    prs = render('arrow "Label" right\nimage "logo.png" "Caption" width 50%\n', tmp_path, name="fonts.pptx")
    slide = prs.slides[0]
    label = next(s for s in slide.shapes if s.shape_type == MSO_SHAPE_TYPE.TEXT_BOX and s.text_frame.text == "Label")
    caption = next(s for s in slide.shapes if s.shape_type == MSO_SHAPE_TYPE.TEXT_BOX and s.text_frame.text == "Caption")
    for box in (label, caption):
        run = box.text_frame.paragraphs[0].runs[0]
        assert run.font.name == "+mn-lt"
        assert _ea_typeface(run) == "+mn-ea"


# ---------------------------------------------------------------------------
# Object identity: names, groups, z-order (docs/spec.md SS3.1, ext)
# ---------------------------------------------------------------------------


def test_no_shape_inherits_the_theme_effect_style(tmp_path: pathlib.Path):
    # python-pptx's <p:style> points each shape at a theme effect style
    # (effectRef idx 2 for a shape, 1 for a connector), which in many real
    # templates is a drop shadow; an empty <a:effectLst/> in spPr, placed
    # after <a:ln> per the schema, overrides it.
    slide = render('box "A"\narrow\nline right then down\ntext "t"\n', tmp_path).slides[0]
    styled = [s for s in slide.shapes if s._element.find(qn("p:style")) is not None]
    assert len(styled) == 4
    for s in styled:
        sp_pr = s._element.spPr
        tags = [child.tag for child in sp_pr]
        assert qn("a:effectLst") in tags, s.name
        assert len(sp_pr.find(qn("a:effectLst"))) == 0
        assert tags.index(qn("a:effectLst")) > tags.index(qn("a:ln"))


def test_shape_names_are_set_on_the_saved_pptx_shapes(tmp_path: pathlib.Path):
    prs = render('box "a"\nWeb: box "b"\n', tmp_path)
    names = [s.name for s in prs.slides[0].shapes]
    assert names == ["box 1", "Web"]


def test_line_and_image_shapes_are_named_too(tmp_path: pathlib.Path):
    _make_image(tmp_path)
    prs = render('arrow right\nimage "logo.png" width 1\n', tmp_path, name="named.pptx")
    names = [s.name for s in prs.slides[0].shapes]
    assert names == ["arrow 1", "image 1"]


def test_text_frame_insets_are_margin_and_vmargin(tmp_path: pathlib.Path):
    prs = render('box "a" width 2\nmargin = 0.2\nvmargin = 0.08\nbox "b" width 2\n', tmp_path)
    a, b = (s for s in prs.slides[0].shapes if s.has_text_frame)
    assert (a.text_frame.margin_left, a.text_frame.margin_right) == (Inches(0.1), Inches(0.1))
    assert (b.text_frame.margin_left, b.text_frame.margin_right) == (Inches(0.2), Inches(0.2))
    assert (a.text_frame.margin_top, a.text_frame.margin_bottom) == (Inches(0.05), Inches(0.05))
    assert (b.text_frame.margin_top, b.text_frame.margin_bottom) == (Inches(0.08), Inches(0.08))


def _languages(prs) -> dict[str, str | None]:
    return {r.text: r.font._rPr.get("lang")
            for s in prs.slides[0].shapes if s.has_text_frame for p in s.text_frame.paragraphs for r in p.runs}


def test_east_asian_text_is_marked_with_its_language(tmp_path: pathlib.Path):
    # issue #44: PowerPoint picks the theme's East Asian font by it, and
    # unmarked, draws the text in its own default font, not the theme's
    # one that `fit` measured with.
    prs = render('box "日本語" "latin" "한국어 漢字"\narrow "ラベル"\n', tmp_path)
    assert _languages(prs) == {"日本語": "ja-JP", "latin": None, "한국어 漢字": "ko-KR", "ラベル": "ja-JP"}


def test_lang_is_the_language_of_han_with_no_kana_or_hangul(tmp_path: pathlib.Path):
    # Each object's own, as it stood when the object was written.
    prs = render('box "東京"\nlang = "zh-CN"\nbox "北京" "東京タワー" "서울"\nlang = "zh-TW"\narrow "臺北"\n', tmp_path)
    assert _languages(prs) == {"東京": "ja-JP", "北京": "zh-CN", "東京タワー": "ja-JP", "서울": "ko-KR", "臺北": "zh-TW"}


def test_a_templates_settings_file_sets_lang(tmp_path: pathlib.Path):
    result = resolve_for_pptx(parse('box "北京"\n'), settings_text='lang = "zh-CN"\n')
    assert result.shapes[0].lang == "zh-CN"


@pytest.mark.parametrize("value", ['"en-US"', '""', "3"])
def test_lang_is_a_chinese_japanese_or_korean_language(value: str):
    with pytest.raises(LayoutError, match="lang"):
        resolve_for_pptx(parse(f'lang = {value}\nbox "北京"\n'))


@pytest.mark.parametrize(("text", "lang", "language"), [
    ("plain", "zh-CN", None),
    ("北京", "zh-CN", "zh-CN"),
    ("ＡＢ", "ko-KR", "ko-KR"),  # full-width forms alone: no script of their own
    ("ｶﾀｶﾅ", "zh-CN", "ja-JP"),  # half-width katakana
    ("ᄒᆞᆫ", "ja-JP", "ko-KR"),  # Hangul jamo
    ("漢字かな한글", "zh-CN", "ko-KR"),  # Hangul over kana
])
def test_text_language_is_by_script(text: str, lang: str, language: str | None):
    from pikslide.pptx_writer import text_language

    assert text_language(text, lang) == language


@pytest.mark.parametrize(("language", "script"), [
    ("ja-JP", "Jpan"), ("ko-KR", "Hang"), ("zh-CN", "Hans"), ("zh-SG", "Hans"), ("zh", "Hans"),
    ("zh-TW", "Hant"), ("zh-HK", "Hant"), ("zh-MO", "Hant"), ("zh-Hant", "Hant"), ("zh-Hans-HK", "Hans"),
])
def test_a_languages_theme_script(language: str, script: str):
    from pikslide.pptx_writer import _language_script

    assert _language_script(language) == script


def test_text_that_needs_shaping_is_set_by_pillow():
    # issue #49: pikslide sets text a character at a time, but not where
    # characters change with their neighbours.
    from pikslide.pptx_writer import _needs_shaping

    assert all(map(_needs_shaping, ["مرحبا", "שלום", "नमस्ते", "ที่นี่"]))
    assert not any(map(_needs_shaping, ["AVATAR Toyota", "日本語のテキスト、です。", "한국어 텍스트", "Ελληνικά"]))


class _RecordingIndex:
    """Finds no font, and records each family asked for."""

    def __init__(self):
        self.asked = []

    def find(self, family, bold=False, italic=False):
        self.asked.append(family)
        return None


def test_fit_measures_with_the_theme_font_for_the_texts_language():
    # The built-in Office theme's: ＭＳ Ｐゴシック, 맑은 고딕, 宋体, 新細明體.
    def asked(src: str) -> set[str]:
        index = _RecordingIndex()
        resolve_for_pptx(parse(src), font_index=index)
        return set(index.asked) - {"Calibri"}

    assert asked('box "東京" fit\n') == {"ＭＳ Ｐゴシック"}
    assert asked('box "서울" fit\n') == {"맑은 고딕"}
    assert asked('lang = "zh-CN"\nbox "北京" fit\n') == {"宋体"}
    assert asked('lang = "zh-TW"\nbox "臺北" "東京タワー" fit vertical\n') == {"新細明體", "ＭＳ Ｐゴシック"}


def test_the_direct_renderer_draws_with_the_theme_font_for_the_texts_language():
    from pikslide.pptx_writer import PilFontMetrics

    index = _RecordingIndex()
    PilFontMetrics(font_index=index).run_fonts("北京 Beijing", [], None, "", 80, "zh-CN")
    assert set(index.asked) == {"宋体", "Calibri"}


def _template_with_fonts(tmp_path: pathlib.Path, latin: str, jpan: str) -> pathlib.Path:
    src = pathlib.Path(pptx.__file__).parent / "templates" / "default.pptx"
    out = tmp_path / "template.pptx"
    with zipfile.ZipFile(src) as zin, zipfile.ZipFile(out, "w") as zout:
        for item in zin.infolist():
            data = zin.read(item.filename)
            if item.filename == "ppt/theme/theme1.xml":
                data = (
                    data.decode("utf-8")
                    .replace('<a:latin typeface="Calibri"/>', f'<a:latin typeface="{latin}"/>')
                    .replace('<a:font script="Jpan" typeface="ＭＳ Ｐゴシック"/>', f'<a:font script="Jpan" typeface="{jpan}"/>')
                    .encode("utf-8")
                )
            zout.writestr(item, data)
    return out


def test_fit_measures_with_the_templates_theme_fonts(tmp_path: pathlib.Path):
    class RecordingIndex:
        def __init__(self):
            self.asked = []

        def find(self, family, bold=False, italic=False):
            self.asked.append((family, bold))
            return None

    template = _template_with_fonts(tmp_path, "Latin Theme Font", "和文テーマフォント")
    index = RecordingIndex()
    result = resolve_for_pptx(parse('box "a 和" "b" bold fit\n'), template_path=str(template), font_index=index)
    assert set(index.asked) == {("Latin Theme Font", False), ("和文テーマフォント", False), ("Latin Theme Font", True)}
    # Not installed: measured with a substitute, and said so.
    assert any("Latin Theme Font" in w for w in result.stand_ins)
    assert any("和文テーマフォント" in w for w in result.stand_ins)


# ---------------------------------------------------------------------------
# A template's own defaults (docs/spec.md SS3.8): its theme's default
# shape's text insets, as `margin` and `vmargin`.
# ---------------------------------------------------------------------------

_BUILT_IN_SP_DEF = "<a:spDef><a:spPr/><a:bodyPr/>"


def _theme_with_default_shape(body_pr: str) -> bytes:
    """The built-in template's theme, with `body_pr` as its default
    shape's `<a:bodyPr>`."""
    src = pathlib.Path(pptx.__file__).parent / "templates" / "default.pptx"
    with zipfile.ZipFile(src) as z:
        theme = z.read("ppt/theme/theme1.xml").decode("utf-8")
    assert _BUILT_IN_SP_DEF in theme
    return theme.replace(_BUILT_IN_SP_DEF, f"<a:spDef><a:spPr/>{body_pr}").encode("utf-8")


def _template_with_default_shape(tmp_path: pathlib.Path, body_pr: str) -> pathlib.Path:
    src = pathlib.Path(pptx.__file__).parent / "templates" / "default.pptx"
    out = tmp_path / "template.pptx"
    with zipfile.ZipFile(src) as zin, zipfile.ZipFile(out, "w") as zout:
        for item in zin.infolist():
            data = zin.read(item.filename)
            if item.filename == "ppt/theme/theme1.xml":
                data = _theme_with_default_shape(body_pr)
            zout.writestr(item, data)
    return out


_TEMPLATE_INSETS = '<a:bodyPr lIns="54000" tIns="28800" rIns="54000" bIns="28800"/>'


def test_template_default_shape_insets_become_margin_and_vmargin(tmp_path: pathlib.Path):
    # Issue #15: PowerPoint applies them only to a shape inserted from its
    # own UI, so pikslide writes them itself.
    template = _template_with_default_shape(tmp_path, _TEMPLATE_INSETS)
    [shape] = resolve_for_pptx(parse('box "a" fit\n'), template_path=str(template)).shapes
    assert (shape.text_margin, shape.text_vmargin) == pytest.approx((54000 / 914400, 28800 / 914400))
    # With no template, the prelude's.
    [shape] = resolve_for_pptx(parse('box "a" fit\n')).shapes
    assert (shape.text_margin, shape.text_vmargin) == (0.1, 0.05)


def test_settings_file_and_program_override_the_template_defaults(tmp_path: pathlib.Path):
    template = _template_with_default_shape(tmp_path, _TEMPLATE_INSETS)
    result = resolve_for_pptx(
        parse('box "a"\nmargin = 0.3\nbox "b"\n'), template_path=str(template), settings_text="vmargin = 0.07\n"
    )
    a, b = result.shapes
    assert (a.text_margin, a.text_vmargin) == pytest.approx((54000 / 914400, 0.07))
    assert (b.text_margin, b.text_vmargin) == pytest.approx((0.3, 0.07))


@pytest.mark.parametrize(
    ("body_pr", "expected"),
    [
        ("<a:bodyPr/>", {}),  # the built-in Office theme's: nothing to set
        ('<a:bodyPr wrap="none" anchor="ctr"/>', {}),
        # Only the insets written there; when the two sides differ, the larger.
        ('<a:bodyPr lIns="45720" rIns="91440"/>', {"margin": 0.1}),
        ('<a:bodyPr bIns="0"/>', {"vmargin": 0.0}),
    ],
)
def test_template_defaults_are_the_insets_written_in_the_default_shape(body_pr: str, expected: dict):
    from pikslide.pptx_writer import template_defaults_from_xml

    assert template_defaults_from_xml(_theme_with_default_shape(body_pr)) == pytest.approx(expected)


def test_fit_measures_with_typeface_over_the_theme(tmp_path: pathlib.Path):
    class RecordingIndex:
        asked = set()

        def find(self, family, bold=False, italic=False):
            self.asked.add(family)
            return None

    index = RecordingIndex()
    resolve_for_pptx(parse('typeface = "Some Face"\nbox "a 和" fit\n'), font_index=index)
    assert index.asked == {"Some Face"}


def test_line_label_textbox_naming(tmp_path: pathlib.Path):
    prs = render('Conn: arrow "Top" "Bottom" right\n', tmp_path)
    boxes = {s.text_frame.text: s.name for s in prs.slides[0].shapes if s.shape_type == MSO_SHAPE_TYPE.TEXT_BOX}
    assert boxes["Top"] in ("Conn text 1", "Conn text 2")
    assert boxes["Bottom"] in ("Conn text 1", "Conn text 2")
    assert boxes["Top"] != boxes["Bottom"]


def test_a_name_two_objects_have_is_one_each_on_the_slide(tmp_path: pathlib.Path):
    # Issue #21: the second block's shapes move on to -2, and so do the
    # text boxes of its arrow's label.
    prs = render('[ Start: box "a"; arrow "go" ]\n[ Start: box "b"; arrow "go" ]\n', tmp_path)
    assert [s.name for s in prs.slides[0].shapes] == [
        "Start", "arrow 1", "arrow 1 text 1", "Start-2", "arrow 1-2", "arrow 1-2 text 1"]


def test_a_text_with_no_strings_draws_nothing(tmp_path: pathlib.Path):
    # Issue #36: a macro's optional label, left out, used to leave an empty
    # shape in the Selection Pane. It's still laid out and referred to,
    # isn't in --check's list, and doesn't take a name from a drawn object.
    src = 'T: text at (0, 0)\nbox "a" with .n at T\n[ T: box "b" ] at (2, 0)\ntext\n'
    prs = render(src, tmp_path)
    assert [s.name for s in prs.slides[0].shapes] == ["box 1", "T"]
    result = resolve_for_pptx(parse(src), base_dir=str(tmp_path))
    assert [obj["name"] for obj in object_list(flatten_shapes(result.shapes))] == ["box 1", "T"]
    assert result.shapes[1].cy + result.shapes[1].h / 2 == pytest.approx(0)


def _tree(shapes) -> list:
    return [(s.name, _tree(s.shapes)) if s.shape_type == MSO_SHAPE_TYPE.GROUP else s.name for s in shapes]


def test_a_grouped_block_is_a_powerpoint_group_that_moves_and_scales_nothing(tmp_path: pathlib.Path):
    # Issue #36: a block written as a group, named as a drawn object is;
    # its frame is its children's, so they stay where they were drawn.
    src = 'Gw: [ A: box "a"; arrow; [ box "x"; box "y" ] group ] group\nbox "b"\n[ box "c" ] group\n'
    prs = render(src, tmp_path)
    assert _tree(prs.slides[0].shapes) == [
        # the second block in its scope, Gw being the first, as `2nd block` is
        ("Gw", ["A", "arrow 1", ("block 1", ["box 1", "box 2"])]), "box 1-2", ("block 2", ["box 1-3"])]
    for group in (s for s in prs.slides[0].shapes if s.shape_type == MSO_SHAPE_TYPE.GROUP):
        xfrm = group._element.grpSpPr.find(qn("a:xfrm"))
        off, ext = xfrm.find(qn("a:off")), xfrm.find(qn("a:ext"))
        ch_off, ch_ext = xfrm.find(qn("a:chOff")), xfrm.find(qn("a:chExt"))
        assert (off.get("x"), off.get("y"), ext.get("cx"), ext.get("cy")) == (
            ch_off.get("x"), ch_off.get("y"), ch_ext.get("cx"), ch_ext.get("cy"))
    # the same places as with no groups at all
    flat = render(src.replace(" group", ""), tmp_path, "flat.pptx")

    def places(shapes) -> list:
        out = []
        for s in shapes:
            out += places(s.shapes) if s.shape_type == MSO_SHAPE_TYPE.GROUP else [(s.left, s.top, s.width, s.height)]
        return out

    assert places(prs.slides[0].shapes) == places(flat.slides[0].shapes)


def test_a_line_attaches_to_an_object_in_a_group(tmp_path: pathlib.Path):
    prs = render("G: [ A: box ] group\nB: box at (2, 0)\narrow from G.A.e to B.w attach\n", tmp_path)
    group, b, arrow = prs.slides[0].shapes
    [a] = group.shapes
    cxn = arrow._element.find(qn("p:nvCxnSpPr")).find(qn("p:cNvCxnSpPr"))
    assert cxn.find(qn("a:stCxn")).get("id") == str(a.shape_id)
    assert cxn.find(qn("a:endCxn")).get("id") == str(b.shape_id)


def test_vertical_text_is_powerpoints_east_asian_vertical(tmp_path: pathlib.Path):
    prs = render('box "店頭" vertical fit\ntext "窓口" vertical\nbox "横"\n', tmp_path)
    verts = [s.text_frame._bodyPr.get("vert") for s in prs.slides[0].shapes]
    assert verts == ["eaVert", "eaVert", None]


def _listed_extent(objects: list[dict]) -> tuple[float, float, float, float]:
    """The box round all that object_list() gives: what a caller of
    render_into() measures a diagram by (issue #21)."""
    xs: list[float] = []
    ys: list[float] = []
    for obj in objects:
        boxes = [*obj.get("labels", []), *([] if "points" in obj else [obj])]
        for box in boxes:
            xs += [box["x"] - box["wid"] / 2, box["x"] + box["wid"] / 2]
            ys += [box["y"] - box["ht"] / 2, box["y"] + box["ht"] / 2]
        for x, y in [*obj.get("points", []), *obj.get("leader", [])]:
            xs.append(x)
            ys.append(y)
    return min(xs), min(ys), max(xs), max(ys)


@pytest.mark.parametrize("text", [
    *(path.read_text(encoding="utf-8") for path in EXAMPLE_FILES),
    # A line's labels stick out past it, and a callout3's bend past its tip.
    'A: box "A" ht 0.2in\narrow 0.8in "a much longer label than the arrow" "on two lines" above\nbox "B" ht 0.2in\n',
    'C: shape callout3 "note" wid 2in ht 0.6in\n',
])
def test_the_object_list_covers_all_that_is_drawn(text: str):
    result = resolve_for_pptx(parse(text))
    listed = _listed_extent(object_list(flatten_shapes(result.shapes)))
    assert listed == pytest.approx(_content_bbox(result), abs=0.01)


def test_block_is_flattened_not_grouped(tmp_path: pathlib.Path):
    # A "block" ([ ... ], docs/spec.md SS3.1) is never rendered as a
    # PowerPoint group (ext: PowerPoint's own group-resize math was found
    # to silently distort a group's children's sizes) -- its children
    # become ordinary, individually-selectable top-level shapes instead;
    # the block's own label ("Outer") has no PowerPoint shape of its own.
    prs = render('Outer: [ A: box "x"; B: box "y" ]\n', tmp_path)
    top = prs.slides[0].shapes
    assert [s.name for s in top] == ["A", "B"]
    assert all(s.shape_type != MSO_SHAPE_TYPE.GROUP for s in top)


def test_nested_blocks_are_flattened_with_correct_positions(tmp_path: pathlib.Path):
    prs = render(
        'box "before"\n'
        'Outer: [\n'
        '  A: box "a"\n'
        '  Inner: [ D: box "d" ]\n'
        ']\n',
        tmp_path,
    )
    top = prs.slides[0].shapes
    # No group anywhere, at any nesting depth -- every shape, however
    # deeply nested in the source, ends up a flat, top-level sibling.
    assert [s.name for s in top] == ["box 1", "A", "D"]
    assert all(s.shape_type != MSO_SHAPE_TYPE.GROUP for s in top)
    before, a, d = top
    # "a"/"d" sit where the layout placed them in the shared, global pik
    # coordinate space -- to the right of "before", not at some
    # block-local origin (there is no local frame to translate out of
    # anymore, since there's no group to have positioned them relative to).
    assert a.left.inches > before.left.inches + before.width.inches - 0.01
    assert d.left.inches > before.left.inches + before.width.inches - 0.01


def test_behind_places_the_shape_earlier_in_z_order(tmp_path: pathlib.Path):
    # Z-order is draw order (docs/spec.md SS3.1): the shape added *first*
    # ends up visually behind one added later, so "C behind A" must put C
    # before A in the saved shape list.
    prs = render('A: box "a"\nB: box "b"\nC: box "c" behind A\n', tmp_path)
    assert [s.name for s in prs.slides[0].shapes] == ["C", "A", "B"]


def test_preset_shape_renders_as_the_named_autoshape(tmp_path: pathlib.Path):
    prs = render('shape chevron "Step 1"\n', tmp_path)
    shape = prs.slides[0].shapes[0]
    assert shape.auto_shape_type == MSO_SHAPE.CHEVRON
    assert shape.text_frame.text == "Step 1"


def test_bare_round_rect_preset_keeps_pptx_own_default_corner(tmp_path: pathlib.Path):
    # Checked: python-pptx's own fresh-shape default is ~1/6, not 0 -- a
    # bare `shape roundRect` (no explicit `rad`) must not flatten that.
    prs = render('shape roundRect "x"\n', tmp_path)
    shape = prs.slides[0].shapes[0]
    assert shape.auto_shape_type == MSO_SHAPE.ROUNDED_RECTANGLE
    assert shape.adjustments[0] == pytest.approx(0.16667, abs=0.001)


def test_explicit_rad_on_a_round_rect_preset_overrides_the_corner(tmp_path: pathlib.Path):
    prs = render('shape roundRect "x" rad 0.1 width 1 height 1\n', tmp_path)
    shape = prs.slides[0].shapes[0]
    assert shape.adjustments[0] == pytest.approx(0.1, abs=0.01)


def _make_image(tmp_path: pathlib.Path, name: str = "logo.png") -> None:
    from PIL import Image

    Image.new("RGB", (400, 200), "white").save(tmp_path / name)


def test_image_renders_as_a_picture(tmp_path: pathlib.Path):
    _make_image(tmp_path)
    prs = render('image "logo.png" width 2\n', tmp_path)
    picture = prs.slides[0].shapes[0]
    assert picture.shape_type == MSO_SHAPE_TYPE.PICTURE
    assert picture.width.inches == pytest.approx(2.0)
    assert picture.height.inches == pytest.approx(1.0)  # 400x200 source, aspect preserved


def test_image_alt_text_is_the_actual_saved_description(tmp_path: pathlib.Path):
    # python-pptx 1.0.2 has no real alt_text property (checked: a plain
    # instance attribute, never serialized) -- this must be the real
    # p:cNvPr/@descr the saved file actually carries.
    _make_image(tmp_path)
    prs = render('image "logo.png" alt "A logo"\n', tmp_path)
    picture = prs.slides[0].shapes[0]
    descr = picture._element.nvPicPr.cNvPr.get("descr")
    assert descr == "A logo"


def test_image_text_becomes_a_centred_caption_textbox(tmp_path: pathlib.Path):
    _make_image(tmp_path)
    prs = render('image "logo.png" "Caption" width 2\n', tmp_path)
    picture, caption = prs.slides[0].shapes
    assert picture.shape_type == MSO_SHAPE_TYPE.PICTURE
    assert caption.shape_type == MSO_SHAPE_TYPE.TEXT_BOX
    assert caption.text_frame.text == "Caption"
    # centred over the picture, not offset above/below like a line's label.
    assert caption.left == picture.left
    assert caption.top == picture.top


# ---------------------------------------------------------------------------
# SVG images (docs/spec.md SS3.5, ext): a PNG fallback plus the real SVG,
# via the OOXML SVG-picture extension -- checked against real PowerPoint
# separately (it renders the SVG, not the fallback, when they differ).
# ---------------------------------------------------------------------------


def _make_svg(tmp_path: pathlib.Path, name: str = "icon.svg", w: int = 200, h: int = 200) -> pathlib.Path:
    path = tmp_path / name
    path.write_text(
        f'<svg xmlns="http://www.w3.org/2000/svg" width="{w}" height="{h}" '
        f'viewBox="0 0 {w} {h}"><circle cx="{w / 2}" cy="{h / 2}" r="{min(w, h) / 2}" fill="green"/></svg>',
        encoding="utf-8",
    )
    return path


def test_svg_renders_as_a_picture_sized_by_aspect_ratio(tmp_path: pathlib.Path, rsvg_convert):
    _make_svg(tmp_path, w=400, h=200)
    prs = render('image "icon.svg" width 2\n', tmp_path)
    picture = prs.slides[0].shapes[0]
    assert picture.shape_type == MSO_SHAPE_TYPE.PICTURE
    assert picture.width.inches == pytest.approx(2.0)
    assert picture.height.inches == pytest.approx(1.0)  # 400x200, aspect preserved


def test_svg_has_a_real_blip_and_the_svg_extension(tmp_path: pathlib.Path, rsvg_convert):
    _make_svg(tmp_path)
    prs = render('image "icon.svg" width 1\n', tmp_path)
    picture = prs.slides[0].shapes[0]
    blip = picture._element.blipFill.blip
    assert blip.get(qn("r:embed"))  # the PNG fallback -- add_picture()'s normal blip
    ext = blip.find(qn("a:extLst") + "/" + qn("a:ext"))
    assert ext is not None
    assert ext.get("uri") == "{96DAC541-7B7A-43D3-8B79-37D633B846F1}"
    svg_blip = ext[0]
    assert svg_blip.tag.endswith("}svgBlip")
    svg_rId = svg_blip.get(qn("r:embed"))
    svg_part = picture.part.related_part(svg_rId)
    assert svg_part.content_type == "image/svg+xml"
    assert svg_part.blob.startswith(b"<svg") or b"<svg" in svg_part.blob[:100]


def test_svg_alt_text_is_the_actual_saved_description(tmp_path: pathlib.Path, rsvg_convert):
    _make_svg(tmp_path)
    prs = render('image "icon.svg" alt "A circle"\n', tmp_path)
    picture = prs.slides[0].shapes[0]
    assert picture._element.nvPicPr.cNvPr.get("descr") == "A circle"


def test_svg_without_rsvg_convert_is_a_clear_error(tmp_path: pathlib.Path, monkeypatch):
    monkeypatch.setattr("shutil.which", lambda _name: None)
    _make_svg(tmp_path)
    with pytest.raises(LayoutError, match="rsvg-convert"):
        render('image "icon.svg"\n', tmp_path)


# ---------------------------------------------------------------------------
# --template: a new standalone deck from another file's theme
# (docs/spec.md SS3.3 rule 1, SS4, ext)
# ---------------------------------------------------------------------------


def _template_deck(tmp_path: pathlib.Path, name: str = "tmpl.pptx") -> pathlib.Path:
    """A deck with one sample slide (to be stripped) whose default theme
    has the built-in Office layouts, so both the blank-default and a
    named-layout case are reachable."""
    prs = Presentation()
    slide = prs.slides.add_slide(prs.slide_layouts[1])
    slide.shapes.title.text = "Sample (should not survive --template)"
    path = tmp_path / name
    prs.save(str(path))
    return path


def _as_potx(pptx_path: pathlib.Path, potx_path: pathlib.Path) -> None:
    """Build a `.potx` by rewriting `pptx_path`'s own content types --
    the reverse of `_normalize_potx()`, so tests don't depend on a real
    `.potx` file existing anywhere on the machine."""
    with zipfile.ZipFile(str(pptx_path)) as zin:
        content_types = zin.read("[Content_Types].xml").decode("utf-8")
    content_types = content_types.replace(
        "presentationml.presentation.main+xml", "presentationml.template.main+xml"
    )
    with zipfile.ZipFile(str(pptx_path)) as zin, zipfile.ZipFile(str(potx_path), "w", zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            data = zin.read(item.filename)
            if item.filename == "[Content_Types].xml":
                data = content_types.encode("utf-8")
            zout.writestr(item, data)


def _from_template(text: str, template: pathlib.Path, tmp_path: pathlib.Path, name: str = "out.pptx", **kwargs):
    from pikslide.pptx_writer import write_pptx_from_template

    result = resolve_for_pptx(parse(text))
    out = tmp_path / name
    write_pptx_from_template(result, str(template), str(out), **kwargs)
    return Presentation(str(out))


def test_template_strips_the_sample_slide_and_keeps_its_slide_size(tmp_path: pathlib.Path):
    tmpl = _template_deck(tmp_path)
    prs = _from_template('box "Web"\n', tmpl, tmp_path)
    assert len(prs.slides) == 1
    assert "Sample" not in (prs.slides[0].shapes.title.text if prs.slides[0].shapes.title else "")
    assert (prs.slide_width.inches, prs.slide_height.inches) == (10, 7.5)  # the template's own


# The built-in template's Title and Content layout sets content here
# (inches): below the title, clear of the date, footer and slide number.
_MASTER_BODY = (0.5, 1.75)


def test_diagram_goes_at_the_top_left_of_the_content_area(tmp_path: pathlib.Path):
    # Title and Content's content placeholder.
    tmpl = _template_deck(tmp_path)
    prs = _from_template('box "Web" width 1 height 0.5\nbox "App" width 1 height 1\n', tmpl, tmp_path)
    web, app = prs.slides[0].shapes
    assert web.left.inches == pytest.approx(_MASTER_BODY[0], abs=1e-4)
    assert app.top.inches == pytest.approx(_MASTER_BODY[1], abs=1e-4)  # the taller one sets the top
    assert web.top.inches == pytest.approx(_MASTER_BODY[1] + 0.25, abs=1e-4)


def test_named_layout_puts_the_diagram_in_place_of_its_content_placeholder(tmp_path: pathlib.Path):
    tmpl = _template_deck(tmp_path)
    prs = _from_template('box "Web"\n', tmpl, tmp_path, layout_name="Title and Content")
    slide = prs.slides[0]
    # The title stays, for the slide's own title; the content placeholder
    # goes, the diagram taking its place.
    assert [p.placeholder_format.idx for p in slide.placeholders] == [0]
    content = next(p for p in slide.slide_layout.placeholders if p.placeholder_format.idx == 1)
    box = next(s for s in slide.shapes if s.name == "box 1")
    assert (box.left, box.top) == (content.left, content.top)


def test_named_layout_with_two_content_placeholders_loses_both(tmp_path: pathlib.Path):
    # The diagram goes in the master's body area, across both columns.
    tmpl = _template_deck(tmp_path)
    prs = _from_template('box "Web"\n', tmpl, tmp_path, layout_name="Two Content")
    assert [p.name for p in prs.slides[0].placeholders] == ["Title 1"]


def test_diagram_bigger_than_the_content_area_is_a_warning(tmp_path: pathlib.Path):
    # Never scaled to fit (docs/spec.md SS4): it runs past the area.
    tmpl = _template_deck(tmp_path)
    fits = resolve_for_pptx(parse("box width 9 height 4.9\n"), template_path=str(tmpl))
    assert fits.warnings == []
    [w] = resolve_for_pptx(parse("box width 9.5 height 1\n"), template_path=str(tmpl)).warnings
    assert w.message == ("the diagram (9.50 x 1.00 in) is bigger than the 'Content Placeholder 2' placeholder of "
                         "layout 'Title and Content' it goes in (9.00 x 4.95 in), and runs past it: box 1")
    assert w.objects == ("box 1",)


def test_a_callouts_tip_past_the_content_area_is_a_warning(tmp_path: pathlib.Path):
    # Issue #30: the box fits, its tip doesn't.
    tmpl = _template_deck(tmp_path)
    [w] = resolve_for_pptx(parse("C: shape wedgeRectCallout wid 1 ht 1 at (0, 0) tip at (9, 0)\n"),
                           template_path=str(tmpl)).warnings
    assert w.message.startswith("the diagram (9.50 x 1.00 in) is bigger than")
    assert w.objects == ("C",)


def test_template_uses_title_and_content_by_default(tmp_path: pathlib.Path):
    # The first layout with exactly one placeholder besides its title,
    # subtitle, date, footer and slide number: not Title Slide (a title and
    # a subtitle), but the next one.
    tmpl = _template_deck(tmp_path)
    prs = _from_template('box "Web"\n', tmpl, tmp_path)
    assert prs.slides[0].slide_layout.name == "Title and Content"
    names = [s.name for s in prs.slides[0].shapes]
    assert names == ["box 1"]  # no placeholders brought in


def test_with_no_title_and_content_layout_the_default_is_blank():
    from pikslide.pptx_writer import _content_placeholder, _resolve_template_layout

    prs = Presentation()
    for layout in [layout for layout in prs.slide_layouts if _content_placeholder(layout) is not None]:
        prs.slide_layouts.remove(layout)
    assert _resolve_template_layout(prs, "").name == "Blank"


@pytest.mark.parametrize(
    ("layout_name", "expected"),
    [
        # One content placeholder: it.
        ("Title and Content", ((0.5, 1.75, 9.0, 4.95), "'Content Placeholder 2' placeholder of layout")),
        ("Section Header", ((0.79, 3.18, 8.5, 1.64), "'Text Placeholder 2' placeholder of layout")),
        # None, or two (both columns): the master's body placeholder.
        ("Blank", ((0.5, 1.75, 9.0, 4.95), "of the slide master")),
        ("Title Only", ((0.5, 1.75, 9.0, 4.95), "of the slide master")),
        ("Two Content", ((0.5, 1.75, 9.0, 4.95), "of the slide master")),
        ("Comparison", ((0.5, 1.75, 9.0, 4.95), "of the slide master")),
    ],
)
def test_content_area_of_each_layout(layout_name: str, expected):
    from pikslide.pptx_writer import _content_area

    prs = Presentation()
    layout = next(layout for layout in prs.slide_layouts if layout.name == layout_name)
    area, what = _content_area(prs, layout)
    assert area == pytest.approx(expected[0], abs=0.01)
    assert expected[1] in what


def _without_master_body(prs):
    master = prs.slide_masters[0]
    for placeholder in list(master.placeholders):
        if placeholder.placeholder_format.type == PP_PLACEHOLDER.BODY:
            placeholder.element.getparent().remove(placeholder.element)
    return prs


@pytest.mark.parametrize(
    ("layout_name", "expected"),
    [
        # Issue #29: below the title, as wide as it, down to the footers.
        ("Title Only", ((0.5, 1.55, 9.0, 5.40), "the area below the 'Title 1' placeholder of layout 'Title Only'")),
        # No title either: the whole slide.
        ("Blank", ((0.0, 0.0, 10.0, 7.5), "the slide")),
    ],
)
def test_content_area_with_no_master_body(layout_name: str, expected):
    from pikslide.pptx_writer import _content_area

    prs = _without_master_body(Presentation())
    layout = next(layout for layout in prs.slide_layouts if layout.name == layout_name)
    area, what = _content_area(prs, layout)
    assert area == pytest.approx(expected[0], abs=0.01)
    assert what == expected[1]


def test_a_diagram_on_a_placeholder_the_slide_keeps_is_a_warning(tmp_path: pathlib.Path):
    # Issue #29: Title Slide's title is where the master's body is.
    tmpl = _template_deck(tmp_path)

    def warnings(text: str, layout_name: str = "Title Slide"):
        return resolve_for_pptx(parse(text), template_path=str(tmpl), layout_name=layout_name).warnings

    [w] = warnings('A: box "A" width 3 height 1.5\n')
    assert w.message == ("the diagram is on the 'Title 1' placeholder of layout 'Title Slide', which stays on the "
                         "slide: A; choose another layout")
    assert w.objects == ("A",)
    assert warnings('box "A" width 3 height 0.5\n') == []  # above it
    assert warnings('box "A" width 3 height 1.5\n', layout_name="") == []  # no placeholders kept
    # A frame to place things by isn't drawn; a straight line is.
    frame = "F: box stroke invis width 9 height 2\n"
    assert warnings(frame) == []
    [w] = warnings(frame + "line from F.w right 9\n")
    assert w.objects == ("line 1",)


def _template_without_layout_types(tmp_path: pathlib.Path) -> pathlib.Path:
    """The built-in template with no layout's `type` set, as is common in
    real ones."""
    src = pathlib.Path(pptx.__file__).parent / "templates" / "default.pptx"
    out = tmp_path / "untyped.pptx"
    with zipfile.ZipFile(src) as zin, zipfile.ZipFile(out, "w") as zout:
        for item in zin.infolist():
            data = zin.read(item.filename)
            if item.filename.startswith("ppt/slideLayouts/slideLayout") and item.filename.endswith(".xml"):
                data = re.sub(rb'(<p:sldLayout\b[^>]*?) type="\w+"', rb"\1", data, count=1)
            zout.writestr(item, data)
    return out


def test_default_layout_brings_no_placeholders_even_when_it_has_some(tmp_path: pathlib.Path):
    # Issue #16: the default layout is chosen for where its content goes,
    # not for an empty title.
    tmpl = _template_without_layout_types(tmp_path)
    prs = _from_template('box "Web"\n', tmpl, tmp_path)
    slide = prs.slides[0]
    assert slide.slide_layout.name == "Title and Content"  # found by its placeholders, not its type
    assert [s.name for s in slide.shapes] == ["box 1"]


def test_template_named_layout_brings_its_title(tmp_path: pathlib.Path):
    tmpl = _template_deck(tmp_path)
    prs = _from_template('box "Web"\n', tmpl, tmp_path, layout_name="Title and Content")
    assert [s.name for s in prs.slides[0].shapes] == ["Title 1", "box 1"]


def test_template_unknown_layout_name_lists_the_known_ones(tmp_path: pathlib.Path):
    tmpl = _template_deck(tmp_path)
    with pytest.raises(LayoutError, match=r"'Blank' \(id 2147483655, master 1\)"):
        _from_template('box "Web"\n', tmpl, tmp_path, layout_name="Nope")


def test_layout_can_be_named_by_its_id():
    from pikslide.pptx_writer import _resolve_template_layout

    assert _resolve_template_layout(Presentation(), "2147483650").name == "Title and Content"


def test_a_layout_name_two_layouts_share_is_an_error_naming_their_ids():
    from pikslide.pptx_writer import _resolve_template_layout

    prs = Presentation()
    prs.slide_layouts[6]._element.cSld.set("name", "Title Only")  # Blank, renamed
    with pytest.raises(LayoutError) as e:
        _resolve_template_layout(prs, "Title Only")
    assert str(e.value) == (
        "2 slide layouts in this template are named 'Title Only': 'Title Only' (id 2147483654, master 1), "
        "'Title Only' (id 2147483655, master 1); name one by its id instead"
    )
    assert _resolve_template_layout(prs, "2147483655") is not None


def test_template_colors_and_fonts_stay_symbolic(tmp_path: pathlib.Path):
    tmpl = _template_deck(tmp_path)
    prs = _from_template('box "Web" fill accent1\n', tmpl, tmp_path)
    shape = prs.slides[0].shapes[0]
    assert shape.fill.fore_color.theme_color == MSO_THEME_COLOR.ACCENT_1
    run = shape.text_frame.paragraphs[0].runs[0]
    assert run.font.name == "+mn-lt"


def test_potx_template_is_normalized_and_used(tmp_path: pathlib.Path):
    pptx_path = _template_deck(tmp_path, "tmpl.pptx")
    potx_path = tmp_path / "tmpl.potx"
    _as_potx(pptx_path, potx_path)
    prs = _from_template('box "Web"\n', potx_path, tmp_path)
    assert len(prs.slides) == 1
    assert [s.name for s in prs.slides[0].shapes] == ["box 1"]


def test_template_file_not_found_is_a_clear_error(tmp_path: pathlib.Path):
    with pytest.raises(LayoutError, match="not found"):
        _from_template('box "Web"\n', tmp_path / "nope.pptx", tmp_path)


def test_pptx_misnamed_as_potx_is_a_clear_error(tmp_path: pathlib.Path):
    # A real .pptx (presentation content type already, not template) saved
    # under a .potx name: _normalize_potx()'s replace() is a no-op, so
    # this must be caught rather than silently "succeeding" on an
    # unmodified file that just happens to already open fine.
    pptx_path = _template_deck(tmp_path, "tmpl.pptx")
    fake_potx = tmp_path / "fake.potx"
    fake_potx.write_bytes(pptx_path.read_bytes())
    with pytest.raises(LayoutError, match="potx"):
        _from_template('box "Web"\n', fake_potx, tmp_path)


# ---------------------------------------------------------------------------
# slide_frame(): the slide --check reports, as the writers make it
# ---------------------------------------------------------------------------


@pytest.mark.parametrize("layout", [None, "", "Title and Content"])
def test_slide_frame_is_the_slide_the_diagram_is_written_on(tmp_path, layout):
    from pikslide.pptx_writer import slide_frame, write_pptx_from_template

    template = None if layout is None else str(_template_deck(tmp_path))
    result = resolve_for_pptx(parse('Web: box "Web" at (1, 2)\n'), template_path=template, layout_name=layout or "")
    out = tmp_path / "out.pptx"
    if template is None:
        write_pptx(result, str(out))
    else:
        write_pptx_from_template(result, template, str(out), layout_name=layout)
    frame = slide_frame(result, template, layout or "")

    prs = Presentation(str(out))
    slide = prs.slides[0]
    web = next(s for s in slide.shapes if s.name == "Web")
    assert (frame["wid"], frame["ht"]) == pytest.approx((prs.slide_width.inches, prs.slide_height.inches))
    # the box's top left, from its place in the diagram and the slide's edges
    assert (1 - 0.375 - frame["left"], frame["top"] - (2 + 0.25)) == pytest.approx(
        (web.left.inches, web.top.inches), abs=1e-3)
    assert frame["placeholders"] == [p.name for p in slide.placeholders]


# ---------------------------------------------------------------------------
# aligned (issue #54)
# ---------------------------------------------------------------------------


def test_an_aligned_lines_labels_are_turned_text_boxes(tmp_path: pathlib.Path):
    prs = render('arrow "up" above "down" below from (0, 0) to (2, 2) aligned\n', tmp_path)
    shapes = {s.name: s for s in prs.slides[0].shapes}
    up, down = shapes["arrow 1 text 1"], shapes["arrow 1 text 2"]
    assert up.rotation == pytest.approx(315.0) and down.rotation == pytest.approx(315.0)
    # Above is up and to the left of the line, below down and to the right.
    def center(s):
        return (s.left + s.width / 2, s.top + s.height / 2)
    (ux, uy), (dx, dy) = center(up), center(down)
    assert ux < dx and uy < dy


def test_check_gives_an_aligned_labels_angle_and_the_box_round_it(tmp_path: pathlib.Path):
    result = resolve_for_pptx(parse('line "a long label" above from (0, 0) to (0, 3) aligned\n'))
    (label,) = object_list(flatten_shapes(result.shapes))[0]["labels"]
    assert label["angle"] == 90.0
    # Turned upright: taller than wide, left of the line it's above.
    assert label["ht"] > label["wid"] and label["x"] < 0
    assert label["y"] == pytest.approx(1.5)


def test_aligned_ljust_starts_at_the_lines_end_along_it(tmp_path: pathlib.Path):
    result = resolve_for_pptx(parse('line "a" above ljust from (0, 0) to (3, 3) aligned\n'))
    (label,) = object_list(flatten_shapes(result.shapes))[0]["labels"]
    assert label["x"] < 0.75 and label["y"] < 0.9  # near the start, not the middle (1.5, 1.5)


def test_an_oval_is_written_as_a_pill(tmp_path: pathlib.Path):
    # issue #52: a rounded rectangle, its corners half its shorter side
    oval = render('oval "Start" fit\n', tmp_path).slides[0].shapes[0]
    assert oval.auto_shape_type == MSO_SHAPE.ROUNDED_RECTANGLE
    assert oval.adjustments[0] == pytest.approx(0.5)


def test_wrap_wraps_in_powerpoint_and_takes_up_its_lines(tmp_path: pathlib.Path):
    # Issue #115: as tall as the lines the fonts' own widths make.
    src = 'text "one two three four five six seven" ljust wrap width 1\n'
    [shape] = render(src, tmp_path).slides[0].shapes
    assert shape.text_frame.word_wrap is True
    result = resolve_for_pptx(parse(src))
    metrics = PilFontMetrics()
    [(text, flags)] = result.shapes[0].texts
    widths = metrics.line_widths(text, flags, None, "", "ja-JP", 0.8)
    assert len(widths) > 1 and max(widths) <= 0.8
    assert result.shapes[0].h == pytest.approx(len(widths) * metrics.line_height() + 0.1)
    [(x0, y0, x1, y1)] = _text_rects(result.shapes[0], metrics)
    assert (x1 - x0, y1 - y0) == pytest.approx((max(widths), len(widths) * metrics.line_height()))


def test_top_and_bottom_are_powerpoints_anchors(tmp_path: pathlib.Path):
    # Issue #116.
    prs = render('box "a" top\nbox "a"\nbox "a" bottom\ntext "a" wid 1 ht 1 top\n', tmp_path)
    anchors = [s.text_frame._bodyPr.get("anchor") for s in prs.slides[0].shapes]
    assert anchors == ["t", "ctr", "b", "t"]


def test_text_at_the_top_is_clear_of_an_object_at_the_middle():
    src = 'A: box "Title" {} wid 2 ht 2\nB: box "in it" fit at A\n'

    def warned(name: str) -> bool:
        return any("A" in w.objects for w in resolve_for_pptx(parse(src.format(name))).warnings)

    assert (warned(""), warned("top"), warned("bottom")) == (True, False, False)


def test_a_list_is_powerpoints_own(tmp_path: pathlib.Path):
    # Issue #118: its marks, their fonts and the hanging indent.
    src = ('box "Title" "a" bullet "b" bullet check level 2 "c" number "d" number circled "e" number roman '
           'ljust fit\ntypeface = "Arial"; box "f" number ljust fit\n')
    first, second = render(src, tmp_path).slides[0].shapes
    items = []
    for para in [*first.text_frame.paragraphs, *second.text_frame.paragraphs]:
        pPr = para._p.pPr
        what = pPr[-1]
        font = pPr.find(qn("a:buFont"))
        items.append((what.get("char") or what.get("type"), None if font is None else font.get("typeface"),
                      round(int(pPr.get("marL")) / 12700, 3), round(int(pPr.get("indent")) / 12700, 3), pPr.get("lvl")))
        # In the order the schema has them, after the spacing.
        assert pPr[0].tag == qn("a:lnSpc")
    assert items == [
        (None, None, 0, 0, None), ("l", "Wingdings", 9.975, -9.975, None), ("\u00fc", "Wingdings", 19.95, -9.975, "1"),
        ("arabicPeriod", "+mj-lt", 13.545, -13.545, None), ("circleNumDbPlain", "+mj-ea", 13.545, -13.545, None),
        ("romanLcPeriod", "+mj-lt", 13.545, -13.545, None), ("arabicPeriod", "Arial", 13.545, -13.545, None)]
    # A string with no mark has none, whatever a template's text style says.
    assert first.text_frame.paragraphs[0]._p.pPr[-1].tag == qn("a:buNone")


@pytest.mark.parametrize("mark, char, size", [
    ("bullet", "l", "80000"), ("bullet circle", "\u00a1", "70000"), ("bullet square", "n", "80000"),
    ("bullet box", "o", "70000"), ("bullet check", "\u00fc", "80000"), ("number", None, None),
])
def test_a_bullet_is_smaller_than_its_text(mark, char, size, tmp_path: pathlib.Path):
    # Issue #122: Wingdings' plain circles and squares, not the menu's own.
    [shape] = render(f'box "a" {mark} ljust fit\n', tmp_path).slides[0].shapes
    pPr = shape.text_frame.paragraphs[0]._p.pPr
    bullet, percent = pPr.find(qn("a:buChar")), pPr.find(qn("a:buSzPct"))
    assert (bullet.get("char") if bullet is not None else None) == char
    assert (percent.get("val") if percent is not None else None) == size


def test_a_lists_missing_mark_font_is_no_warning():
    metrics = PilFontMetrics(font_index=FontIndex([]))
    metrics.missing.clear()
    assert metrics.mark_run(ast.ListMark("bullet", "check"), "check", "a", [], "", 20) is None
    assert metrics.mark_width(ast.ListMark("number"), "1.", "a", [], None, "") > 0
    assert metrics.missing == set()


def test_a_list_items_place_takes_in_its_mark():
    src = 'box "one two three four five six" bullet level 2 ljust wrap width 2\n'
    [shape] = resolve_for_pptx(parse(src)).shapes
    metrics = PilFontMetrics()
    [(x0, _y0, x1, _y1)] = _text_rects(shape, metrics)
    lines = metrics.line_widths("one two three four five six", ["ljust"], None, "", "ja-JP", 1.8 - 2 * 0.95 * 10.5 / 72)
    assert len(lines) > 1
    assert x0 == pytest.approx(-1 + 0.1 + 0.95 * 10.5 / 72)
    assert x1 - x0 == pytest.approx(0.95 * 10.5 / 72 + max(lines))


@pytest.mark.parametrize("src, color, transforms", [
    ("box fill accent1 transparent 30%", "schemeClr", [("alpha", "70000")]),
    ("box fill accent1 lighter 40% transparent 30%", "schemeClr",
     [("lumMod", "60000"), ("lumOff", "40000"), ("alpha", "70000")]),
    ("shape cube fill 0xff0000 transparent 100%", "srgbClr", [("alpha", "0")]),
    ("line right then up then left close fill red transparent 50%", "srgbClr", [("alpha", "50000")]),
    ("box fill red transparent 0%", "srgbClr", []),
])
def test_a_transparent_fill_is_powerpoints_own(src, color, transforms, tmp_path: pathlib.Path):
    # Issue #119.
    [shape] = render(src + "\n", tmp_path).slides[0].shapes
    [value] = shape._element.spPr.find(qn("a:solidFill"))
    assert value.tag == qn(f"a:{color}")
    assert [(child.tag.split("}")[1], child.get("val")) for child in value] == transforms
    assert shape._element.spPr.find(qn("a:ln")).find(".//" + qn("a:alpha")) is None
