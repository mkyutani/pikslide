"""Tests for pikslide.pik.layout: resolving a parsed AST into concrete geometry.

These tests check the layout mechanics (default sizes, sequential
chaining, at/with/from/to/same/chop, direction changes, nested blocks,
nth/last including the by-text-content fallback) -- see the module
docstring in layout.py for what is deliberately left out.
"""

from __future__ import annotations

import math
import ntpath
import os
import re
import pathlib

import pytest

from pikslide.pik import parse
from pikslide.pik.paths import within
from pikslide.pik.layout import (
    Color,
    LayoutError,
    arrowheads,
    assign_text_slots,
    drawn_size,
    flatten_shapes,
    line_points,
    resolve_layout,
    spline_curves,
    string_indents,
)

FIXTURES_DIR = pathlib.Path(__file__).parent / "fixtures" / "examples"
EXAMPLE_FILES = sorted(FIXTURES_DIR.glob("*.pik"))


def layout(text: str):
    return resolve_layout(parse(text))


# ---------------------------------------------------------------------------
# Official examples: layout must not raise
# ---------------------------------------------------------------------------


@pytest.mark.parametrize("path", EXAMPLE_FILES, ids=lambda p: p.name)
def test_official_example_lays_out_without_error(path: pathlib.Path):
    result = layout(path.read_text(encoding="utf-8"))
    assert len(result.shapes) > 0
    x0, y0, x1, y1 = result.bbox
    assert x1 >= x0 and y1 >= y0


# ---------------------------------------------------------------------------
# Default sizes and sequential chaining
# ---------------------------------------------------------------------------


def test_default_box_size_and_first_object_at_origin():
    result = layout("box\n")
    box = result.shapes[0]
    assert box.kind == "box"
    assert (box.w, box.h) == (0.75, 0.5)
    assert (box.cx, box.cy) == (0.0, 0.0)


def test_boxes_chain_edge_to_edge_when_flowing_right():
    result = layout("box; box\n")
    b1, b2 = result.shapes
    # b2's west edge should land exactly on b1's east edge (touching, no gap/overlap)
    assert b2.cx - b2.w / 2 == pytest.approx(b1.cx + b1.w / 2)
    assert b2.cy == pytest.approx(b1.cy)


def test_direction_statement_changes_chaining_axis():
    result = layout("box; down; box\n")
    b1, b2 = result.shapes
    assert b2.cy + b2.h / 2 == pytest.approx(b1.cy - b1.h / 2)
    assert b2.cx == pytest.approx(b1.cx)


def test_circle_and_ellipse_defaults():
    result = layout("circle; ellipse; oval\n")
    circle, ellipse, oval = result.shapes
    assert (circle.w, circle.h) == (0.5, 0.5)
    assert (ellipse.w, ellipse.h) == (0.75, 0.5)
    assert (oval.w, oval.h) == (1.0, 0.5)


@pytest.mark.parametrize("src", ["circle width 1", "circle height 1",
                                 "circle radius 0.5", "circle diameter 1"])
def test_circle_size_attributes_keep_it_round(src):
    circle = layout(src + "\n").shapes[0]
    assert (circle.w, circle.h, circle.rad) == (1.0, 1.0, 0.5)


# ---------------------------------------------------------------------------
# at / with / from / to / same / chop
# ---------------------------------------------------------------------------


def test_at_pins_absolute_center():
    result = layout("box at (2,3)\n")
    box = result.shapes[0]
    assert (box.cx, box.cy) == (2.0, 3.0)


def test_named_object_edge_reference():
    result = layout("A: box at (0,0)\nB: box at (5,0)\narrow from A.e to B.w\n")
    arrow = result.shapes[2]
    assert arrow.path[0] == pytest.approx((0.375, 0.0))
    assert arrow.path[-1] == pytest.approx((4.625, 0.0))


def test_same_copies_dimensions():
    result = layout("A: box width 2 height 1\nB: box same\n")
    a, b = result.shapes
    assert (b.w, b.h) == (a.w, a.h) == (2.0, 1.0)


def test_chop_trims_line_to_box_boundary():
    result = layout("A: box at (0,0) width 2 height 2\nB: box at (5,0) width 2 height 2\narrow from A to B chop\n")
    arrow = result.shapes[2]
    # A chopped endpoint must land exactly on A's east edge (x=1), not at its center.
    assert arrow.path[0] == pytest.approx((1.0, 0.0))
    assert arrow.path[-1] == pytest.approx((4.0, 0.0))


def test_chop_between_close_circles_stops_at_the_near_edge():
    # Issue #5: the line starts 0.1in from B, closer than B's diameter but
    # outside it -- still chopped to B's boundary, not B's center.
    result = layout(
        "r = 0.24\n"
        "A: circle diameter r at (2.66, 4.03)\n"
        "B: circle diameter r at (2.32, 4.03)\n"
        "arrow from A.w to B.e chop\n"
    )
    arrow = result.shapes[2]
    assert arrow.path[0] == pytest.approx((2.54, 4.03))
    assert arrow.path[-1] == pytest.approx((2.44, 4.03))


def test_name_resolves_by_text_content_when_unlabeled():
    # An object with no explicit "NAME: " label can still be referenced by
    # the exact text it contains (two of the example fixtures rely on
    # exactly this).
    result = layout('box "Foo"\narrow from Foo.e to Foo.e+(1,0)\n')
    box, arrow = result.shapes
    assert arrow.path[0] == pytest.approx(box.edge_point("e"))


# ---------------------------------------------------------------------------
# Line paths: then / go / heading / even-with
# ---------------------------------------------------------------------------


def test_then_forces_separate_path_points():
    result = layout("line right 1 then up 1\n")
    line = result.shapes[0]
    assert line.path == [pytest.approx((0, 0)), pytest.approx((1, 0)), pytest.approx((1, 1))]


def test_consecutive_perpendicular_moves_merge_into_one_diagonal_point():
    # No "then" between them, so the two moves merge into one point.
    result = layout("line right 1 up 1\n")
    line = result.shapes[0]
    assert line.path == [pytest.approx((0, 0)), pytest.approx((1, 1))]


def test_heading_move_uses_compass_angle():
    result = layout("line go 1 heading 90\n")
    line = result.shapes[0]
    # heading 90 == due east
    assert line.path[-1] == pytest.approx((1.0, 0.0), abs=1e-9)


def test_go_until_even_with():
    result = layout("A: box at (5,3)\nline right until even with A\n")
    line = result.shapes[1]
    assert line.path[-1][0] == pytest.approx(5.0)


def test_from_after_movement_rebases_the_whole_path():
    # A "from" appearing *after* a movement
    # attribute shifts every already-recorded point, it doesn't discard them.
    result = layout("line right 1 from (10,10)\n")
    line = result.shapes[0]
    assert line.path == [pytest.approx((10, 10)), pytest.approx((11, 10))]


@pytest.mark.parametrize("src, path", [
    ("line from (1, 1)", [(1, 1), (1.5, 1)]),
    ("down\nline from (1, 1)", [(1, 1), (1, 0.5)]),
    ("arc from (3, 0)", [(3, 0), (3.25, 0.25)]),
])
def test_a_line_with_only_from_goes_its_length_from_there(src: str, path):
    # Not from the previous object's exit, which `from` replaces.
    line = layout("box\n" + src + "\n").shapes[-1]
    assert line.path == [pytest.approx(p) for p in path]


# ---------------------------------------------------------------------------
# Arcs (issue #25): a curve that turns, as pikchr's does
# ---------------------------------------------------------------------------


@pytest.mark.parametrize("src, end, next_center", [
    # ccw by default: ahead arcrad, then left (up) arcrad, and on up.
    ("arc", (0.25, 0.25), (0.25, 0.5)),
    ("arc ccw", (0.25, 0.25), (0.25, 0.5)),
    ("arc cw", (0.25, -0.25), (0.25, -0.5)),
    ("down\narc cw", (-0.25, -0.25), (-0.625, -0.25)),
    ("arc rad 0.5", (0.5, 0.5), (0.5, 0.75)),
])
def test_a_bare_arc_turns_and_the_next_object_goes_the_way_it_turned(src, end, next_center):
    arc, box = layout(src + "\nbox\n").shapes
    assert arc.path == [pytest.approx((0, 0)), pytest.approx(end)]
    assert (box.cx, box.cy) == pytest.approx(next_center)


def test_four_bare_arcs_go_round_to_where_they_started():
    arcs = layout("arc; arc; arc; arc\n").shapes
    assert [a.exit for a in arcs] == [pytest.approx(p) for p in [(0.25, 0.25), (0, 0.5), (-0.25, 0.25), (0, 0)]]


def test_an_arcs_box_is_the_box_round_its_curve():
    # The curve bows out from the chord by a quarter of its length:
    # counterclockwise to the right of the way it goes, clockwise to the left.
    ccw = layout("arc from (0, 0) to (2, 0)\n").shapes[0]
    assert ccw.bbox == pytest.approx((0, -0.5, 2, 0))
    assert (ccw.cx, ccw.cy, ccw.w, ccw.h) == pytest.approx((1, -0.25, 2, 0.5))
    cw = layout("arc cw from (0, 0) to (2, 0)\n").shapes[0]
    assert cw.bbox == pytest.approx((0, 0, 2, 0.5))
    # Its path is still its two ends: what .start, .end and --check give.
    assert cw.path == [pytest.approx((0, 0)), pytest.approx((2, 0))]


@pytest.mark.parametrize("src", ["arc right then up", "arc right 1 then up 1 then left 1", "arc close"])
def test_an_arc_is_one_curve(src: str):
    with pytest.raises(LayoutError, match="an arc is one curve"):
        layout(src + "\n")


@pytest.mark.parametrize("src, hint", [
    ("line right 1 then up 1 fill red", "write `close` on this line"),
    ("spline fill red right 1 then up 1", "write `close` on this spline"),
    ("arc fill red", "an arc can't be closed"),
])
def test_fill_on_a_line_that_isnt_closed_is_an_error(src: str, hint: str):
    # Issue #53: it fills only a closed line, and ignored it would look as if it worked.
    with pytest.raises(LayoutError, match=f"'fill' fills a closed line: {hint}"):
        layout(src + "\n")


def test_fill_before_close_is_as_good_as_after():
    [line] = layout("line fill red right 1 then up 1 close\n").shapes
    assert line.closed and line.fill is not None


def _powerpoint_curves():
    path = pathlib.Path(__file__).parent / "fixtures" / "powerpoint_curves.txt"
    for line in path.read_text(encoding="utf-8").splitlines():
        if line.startswith("#"):
            continue
        points, pieces = line.split(" : ")
        yield ([tuple(float(v) for v in p.split(",")) for p in points.split()],
               [(kind, [tuple(float(v) for v in p.split(",")) for p in rest]) for kind, *rest in
                (piece.split() for piece in pieces.split(" | "))])


def test_a_spline_is_the_curve_powerpoints_curve_draws_through_its_points():
    # Issue #41: as PowerPoint built them through the same points, all Auto
    # Points (tests/fixtures/powerpoint_curves.txt), each curved piece;
    # PowerPoint's straight ones are spline_curves()'s docstring's.
    curved = 0
    for path, pieces in _powerpoint_curves():
        if len(path) < 3:
            continue
        for (kind, want), got in zip(pieces, spline_curves(path), strict=True):
            if kind == "C":
                assert list(got[1:]) == [pytest.approx(p, abs=0.01) for p in want]
                curved += 1
    assert curved == 32


def test_a_spline_passes_through_each_of_its_points_and_its_box_is_the_curves():
    spline = layout("spline from (0, 0) right 1 then up 1 then right 1\n").shapes[0]
    assert spline.path == [pytest.approx(p) for p in [(0, 0), (1, 0), (1, 1), (2, 1)]]
    points = line_points(spline)
    assert all(any(q == pytest.approx(p) for q in points) for p in spline.path)
    # Through (1, 0) heading up and right, the curve dips below the path's box before it.
    x0, y0, x1, y1 = spline.bbox
    assert (x0, x1) == pytest.approx((0, 2)) and y0 < -0.05 and y1 > 1.05
    assert (spline.cy, spline.h) == pytest.approx(((y0 + y1) / 2, y1 - y0))


def test_a_closed_spline_goes_on_round_its_start():
    spline = layout("spline from (0, 0) right 1 then up 1 then left 1 close\n").shapes[0]
    first, *_, last = spline_curves(spline.path)
    # Its first and last control points on one line through the start, each
    # a sixth of the way between the points either side of it.
    assert first[1] == pytest.approx((1 / 6, -1 / 6)) and last[2] == pytest.approx((-1 / 6, 1 / 6))


# ---------------------------------------------------------------------------
# Object identity: names, groups, z-order (docs/spec.md SS3.1, ext)
# ---------------------------------------------------------------------------


def test_unlabeled_objects_get_default_class_n_names():
    result = layout('box "a"\nbox "b"\ncircle "c"\n')
    assert [s.name for s in result.shapes] == ["box 1", "box 2", "circle 1"]


def test_labeled_object_keeps_its_label_as_its_name():
    result = layout('box "a"\nWeb: box "b"\nbox "c"\n')
    assert [s.name for s in result.shapes] == ["box 1", "Web", "box 3"]


def test_default_name_ordinal_counts_labeled_objects_too():
    # "mirrors pik's 2nd box" (SS3.1): a labeled object still occupies a
    # slot in the count, so a default name's number always agrees with
    # what "Nth box" would address for that same object.
    result = layout('box "a"\nWeb: box "b"\nbox "c"\n')
    assert result.shapes[2].name == "box 3"  # not "box 2"


def test_unnamed_block_gets_a_default_block_n_name():
    result = layout('[ box "a" ]\n[ box "b" ]\n')
    assert [s.name for s in result.shapes] == ["block 1", "block 2"]


def test_default_naming_restarts_in_each_block_scope():
    # The ordinal does; a name an object already has moves on to -2.
    result = layout('box "top"\nInner: [ box "a"; box "b" ]\n')
    outer_box = result.shapes[0]
    inner = result.shapes[1]
    assert outer_box.name == "box 1"
    assert [s.name for s in inner.sublist] == ["box 1-2", "box 2"]


def test_a_name_two_objects_have_moves_on_to_one_no_label_can_be():
    # Issue #21: two blocks with a Start each, and a Start_2 of its own,
    # which a label can be and Start-2 can't.
    result = layout(
        'A: [ Start: box "Start"; arrow; box "x" ]\n'
        'B: [ Start: box "Start"; arrow; box "y" ] with .nw at A.sw - (0, 0.3in)\n'
        'Start_2: box "s2" with .w at A.e + (0.3in, 0)\n'
    )
    assert [s.name for s in flatten_shapes(result.shapes)] == [
        "Start", "arrow 1", "box 2", "Start-2", "arrow 1-2", "box 2-2", "Start_2"]


def test_a_name_only_drawn_objects_take():
    # A block's own label, a move's and a place's aren't on the slide.
    result = layout('Start: [ Start: box "a" ]\nM: move\nP: (0, 0)\nM: box with .w at Start.e\nP: box\n')
    assert [s.name for s in flatten_shapes(result.shapes)] == ["Start", "M", "P"]


def test_a_warning_names_an_object_by_the_name_it_takes():
    long = '"a string much too wide for the box it is in"'
    result = layout(f"[ A: box {long} ]\n[ A: box {long} ]\n")
    assert [w.objects for w in result.warnings if "overflows" in w.message] == [("A",), ("A-2",)]
    assert [w.message.split(":")[0] for w in result.warnings if "overflows" in w.message] == ["A", "A-2"]


def test_behind_reorders_the_shape_immediately_before_its_target():
    result = layout('A: box "a"\nB: box "b"\nC: box "c" behind A\n')
    assert [s.name for s in result.shapes] == ["C", "A", "B"]


def test_behind_default_is_source_order():
    result = layout('A: box "a"\nB: box "b"\n')
    assert [s.name for s in result.shapes] == ["A", "B"]


def test_behind_an_undefined_object_is_an_error():
    with pytest.raises(LayoutError):
        layout('box "a" behind NoSuchThing\n')


# ---------------------------------------------------------------------------
# Nested [...] blocks
# ---------------------------------------------------------------------------


def test_nested_block_children_are_translated_to_global_coordinates():
    result = layout("Outer: [ A: box; B: box ] at (10, 10)\n")
    # result.shapes is the *tree* (docs/spec.md SS3.1, ext: a block renders
    # as its own group) -- "Outer" itself, not flattened into A/B directly.
    assert [s.name for s in result.shapes] == ["Outer"]
    outer = result.shapes[0]
    assert outer.kind == "block"
    a = next(s for s in outer.sublist if s.name == "A")
    b = next(s for s in outer.sublist if s.name == "B")
    # children keep their relative layout (edge-to-edge, flowing right)...
    assert b.cx - b.w / 2 == pytest.approx(a.cx + a.w / 2)
    # ...translated so the block's own bbox center sits at (10, 10).
    assert (a.cx + b.cx) / 2 == pytest.approx(10.0)
    # flatten_shapes() gives the flat view instead, for callers that don't
    # care about the block/group structure (bounding-box math, mainly).
    assert {s.name for s in flatten_shapes(result.shapes)} == {"A", "B"}


def test_nth_and_last_within_current_scope():
    # "LABEL: last box" names a *point* at the last box's center (per the
    # PLACENAME COLON position grammar rule) rather than aliasing the box
    # itself, so it isn't drawn -- check it indirectly via a position use.
    result = layout("box; box; box\nP: last box\narrow from P to P+(1,0)\n")
    boxes = [s for s in result.shapes if s.kind == "box"]
    arrow = next(s for s in result.shapes if s.kind == "arrow")
    assert arrow.path[0] == pytest.approx((boxes[-1].cx, boxes[-1].cy))


# ---------------------------------------------------------------------------
# Errors
# ---------------------------------------------------------------------------


def test_undefined_name_raises_layout_error():
    with pytest.raises(LayoutError):
        layout("arrow from Nope.e to Nope.w\n")


def test_undefined_variable_suggests_a_close_match():
    # docs/spec.md SS3.3's own example: "accent7 -> an ordinary
    # undefined-variable error, with a 'did you mean accent1?' hint"
    # (SS5: "unknown names ... are errors with suggestions").
    with pytest.raises(LayoutError, match="did you mean"):
        layout("box fill accent7\n")


def test_undefined_variable_with_nothing_close_has_no_hint():
    with pytest.raises(LayoutError) as exc:
        layout("box fill zzzzzzzzzzzzzzzzzzzz\n")
    assert "did you mean" not in str(exc.value)


def test_missing_image_file_suggests_a_close_match(tmp_path: pathlib.Path):
    _make_image(tmp_path, "logo.png")
    with pytest.raises(LayoutError, match="did you mean logo.png"):
        resolve_layout(parse('image "logoo.png"\n'), base_dir=str(tmp_path))


@pytest.mark.parametrize("src, heads", [
    ("line", (("none", None), ("none", None))),
    ("arrow", (("none", None), ("triangle", None))),
    ("arrow start diamond", (("diamond", None), ("triangle", None))),
    ("arrow end none", (("none", None), ("none", None))),
    ("line <-> end open large", (("triangle", None), ("open", "large"))),
    # whatever the arrow tokens say, wherever they're written
    ("line end open <->", (("triangle", None), ("open", None))),
    ("line start oval small <-", (("oval", "small"), ("none", None))),
    ("spline right then up end stealth", (("none", None), ("stealth", None))),
])
def test_arrowheads_by_end(src, heads):
    assert arrowheads(layout(src + "\n").shapes[0]) == heads


def test_same_copies_the_arrowheads():
    result = layout("line start diamond end open\nline same\n")
    assert arrowheads(result.shapes[1]) == (("diamond", None), ("open", None))


@pytest.mark.parametrize("src, message", [
    ("box end open", "'end open' is only valid on a line, an arrow, a spline or an arc, not a box"),
    ("move end open", "not a move"),
    ("arrow end hollow", "unknown arrowhead 'end hollow': use triangle, open, stealth, diamond, oval or none"),
    ("arrow end none large", "'end none large': no arrowhead has no size"),
])
def test_arrowhead_errors(src, message):
    with pytest.raises(LayoutError, match=re.escape(message)):
        layout(src + "\n")


def test_group_is_only_for_a_block():
    with pytest.raises(LayoutError, match=re.escape("'group' is only valid on a block ([ ... ]), not a box")):
        layout("box group\n")


def test_vertical_text_fits_its_columns():
    # Issue #36: a column a line wide, as long as its text is wide (the
    # flat estimate's metrics measure no vertical advance of their own).
    across = layout('box "店頭" "窓口" fit\n').shapes[0]
    down = layout('box "店頭" "窓口" vertical fit\n').shapes[0]
    margin, vmargin = 0.1, 0.05
    assert down.w - 2 * margin == pytest.approx(across.h - 2 * vmargin)
    assert down.h - 2 * vmargin == pytest.approx(across.w - 2 * margin)


@pytest.mark.parametrize("src, message", [
    ('line "a" vertical', "'vertical' is only valid on an object with text in it"),
    ('box "a" above vertical', "'above' and 'below' don't apply to vertical text"),
])
def test_vertical_errors(src, message):
    with pytest.raises(LayoutError, match=re.escape(message)):
        layout(src + "\n")


def test_vertical_text_longer_than_its_object_is_a_warning():
    [warning] = layout('B: box "店頭の業務フロー" vertical wid 0.5 ht 0.3\n').warnings
    assert warning.message.startswith("B: vertical text overflows the usable height")


class TenthMetrics:
    """A tenth of an inch to a character, a fifth to a line."""

    def text_width(self, text, flags=(), text_sizes=None, typeface="", lang="ja-JP"):
        return 0.1 * len(text)

    def line_height(self, flags=(), text_sizes=None):
        return 0.2


def wrapped(src):
    return resolve_layout(parse(src + "\n"), metrics=TenthMetrics())


@pytest.mark.parametrize("src, height", [
    # Issue #115: 20 characters, 10 to a line, in the text area.
    ('text "01234567890123456789" wrap width 1.2', 0.5),
    ('box "01234567890123456789" wrap width 1.2', 0.5),
    ('box "0123" "01234567890123456789" wrap width 1.2', 0.7),
    ('box "0123" wrap', 0.3),  # boxwid; not boxht
    ('diamond "01234567890123456789" wrap width 2.4', 1.0),
    ('shape flowChartInputOutput "01234567890123456789" wrap width 2', 0.5),
])
def test_wrap_is_as_tall_as_its_lines(src, height):
    result = wrapped(src)
    [shape] = result.shapes
    assert shape.h == pytest.approx(height)
    assert not shape.fit
    assert result.warnings == []


@pytest.mark.parametrize("src", [
    'oval "01234567890123456789" wrap width 1.6',
    'box "01234567890123456789" wrap width 1.2 radius 0.2',
    'cylinder "01234567890123456789" wrap width 1.2',
    'shape rightArrow "01234567890123456789" wrap width 2',
    'shape rightArrow "01234567890123456789" wrap width 2 adjust head.length 0.3',
    'shape rightArrow "01234567890123456789" wrap width 2 rotate 90',
])
def test_wrap_height_is_the_least_that_holds_the_text(src):
    result = wrapped(src)
    [shape] = result.shapes
    assert result.warnings == []
    # A little shorter, and it doesn't.
    [warning] = wrapped(f"{src} height {drawn_size(shape)[1] - 0.01}").warnings
    assert "wrapped text overflows the usable height" in warning.message


def test_wrap_keeps_a_height_given():
    result = wrapped('box "01234567890123456789" wrap width 1.2 height 1')
    assert (result.shapes[0].h, result.warnings) == (1.0, [])
    result = wrapped('box wid 1.2 ht 1; box "01234567890123456789" wrap same')
    assert (result.shapes[1].h, result.warnings) == (1.0, [])
    [warning] = wrapped('B: box "01234567890123456789" wrap width 1.2 height 0.4').warnings
    assert warning.message == ("B: wrapped text overflows the usable height (0.40 in > 0.30 in); "
                               "heighten or widen it, or leave its height out")
    # A circle's is its width.
    [warning] = wrapped('circle "01234567890123456789" wrap width 0.6').warnings
    assert warning.message.endswith("; make it bigger")


@pytest.mark.parametrize("src, message", [
    ('line "a" wrap', "'wrap' is only valid on an object with text in it"),
    ('dot wrap', "'wrap' is only valid on an object with text in it"),
    ('[ box ] wrap', "'wrap' is only valid on an object with text in it"),
    ('text "a" wrap', "'wrap' on a text with no width"),
    ('box "a" wrap fit', "both 'wrap' and 'fit'"),
    ('box "a" vertical wrap', "'wrap' doesn't apply to vertical text"),
    ('box "a" above wrap', "'above' and 'below' don't apply to wrapped text"),
    ('box "a" wrap width 0.1', "leaves its text no room"),
])
def test_wrap_errors(src, message):
    with pytest.raises(LayoutError, match=re.escape(message)):
        wrapped(src)


def test_expr_evaluates_functions_and_variables():
    result = layout("scale = 2\nbox width sqrt(4)*scale\n")
    box = result.shapes[0]
    assert box.w == pytest.approx(4.0)


@pytest.mark.parametrize("y, x, degrees", [(1, 1, 45), (1, -1, 135), (-1, -1, -135), (0, -1, 180), (0, 0, 0)])
def test_atan2_is_in_degrees_counterclockwise_from_the_right(y, x, degrees):
    # issue #36: a line's angle, to turn a shape along it
    result = layout(f"box width 1 + atan2({y}, {x})\n")
    assert result.shapes[0].w == pytest.approx(1 + degrees)


def test_atan2_turns_a_shape_along_a_slanted_line():
    result = layout(
        "A: dot at (0, 0)\nB: dot at (1, -1)\n"
        "T: shape triangle at B rotate 90 - atan2(B.y - A.y, B.x - A.x)\n"
    )
    assert result.shapes[2].rotate == pytest.approx(135)  # pointing down and to the right


# ---------------------------------------------------------------------------
# Colors (docs/spec.md SS2, SS3.3, SS3.7): a type of their own, not a
# number, defined by the prelude rather than a lexer table.
# ---------------------------------------------------------------------------


def test_prelude_defines_css_color_names_as_variables():
    result = layout('box fill red\n')
    assert result.shapes[0].fill == Color(rgb=0xFF0000)


def test_color_name_is_overridable_like_any_variable():
    # A prelude color is an
    # ordinary variable: a later assignment wins.
    result = layout('red = 0x00FF00\nbox fill red\n')
    assert result.shapes[0].fill == Color(rgb=0x00FF00)


def test_hex_literal_and_none_are_colors():
    result = layout('box fill 0x123456\nbox fill none\n')
    assert result.shapes[0].fill == Color(rgb=0x123456)
    assert result.shapes[1].fill is None


def test_theme_color_stays_symbolic_with_lighter_darker():
    result = layout('box fill accent1 lighter 40%\nbox stroke accent2 darker 25%\n')
    assert result.shapes[0].fill == Color(theme_slot="accent1", lum_mod=0.6, lum_off=0.4)
    assert result.shapes[1].color == Color(theme_slot="accent2", lum_mod=0.75, lum_off=0.0)


def test_unknown_theme_slot_is_an_error():
    with pytest.raises(LayoutError):
        layout('box fill theme "notaslot"\n')


def test_arithmetic_on_a_color_is_an_error():
    with pytest.raises(LayoutError):
        layout('myvar = red + 1\nbox\n')


def test_default_text_sizes_come_from_the_prelude():
    result = layout('box "hi"\n')
    assert result.text_sizes["small"] == pytest.approx(9 / 72)
    assert result.text_sizes["medium"] == pytest.approx(10.5 / 72)
    assert result.text_sizes["large"] == pytest.approx(12 / 72)


def test_text_size_is_overridable_like_fill_and_color():
    result = layout('medium = 11pt\nbox "hi"\n')
    assert result.text_sizes["medium"] == pytest.approx(11 / 72)


def test_default_typeface_is_empty_meaning_the_theme_font():
    result = layout('box "hi"\n')
    assert result.typeface == ""


def test_typeface_is_overridable_like_fill_and_color():
    result = layout('typeface = "BIZ UDPGothic"\nbox "hi"\n')
    assert result.typeface == "BIZ UDPGothic"


def test_typeface_must_be_a_string_not_a_number():
    with pytest.raises(LayoutError):
        layout("typeface = 5\nbox\n")


def test_each_shape_captures_its_own_text_sizes_and_typeface():
    # Not LayoutResult.text_sizes/.typeface (the document's *final*
    # values) -- each Shape keeps what was in effect when *it* was
    # written (docs/spec.md SS3.3, ext), so a later override doesn't
    # retroactively change an earlier object.
    result = layout('box "a"\nmedium = 20pt\ntypeface = "Georgia"\nbox "b"\n')
    a, b = result.shapes
    assert a.text_sizes["medium"] == pytest.approx(10.5 / 72)
    assert a.typeface == ""
    assert b.text_sizes["medium"] == pytest.approx(20 / 72)
    assert b.typeface == "Georgia"
    # LayoutResult.text_sizes/.typeface still reflect the final state, as
    # before -- a document-wide summary, not what any one shape used.
    assert result.text_sizes["medium"] == pytest.approx(20 / 72)
    assert result.typeface == "Georgia"


def test_fit_measurement_tracks_a_medium_override_at_the_objects_own_position():
    # Previously PilFontMetrics-style real measurement never tracked an
    # override at all, anywhere (pik/layout.py's own _ApproxMetrics
    # fallback, used here via layout(), always did -- it reads ctx.vars
    # live). Still checked here at the layout level via the explicit
    # `text_sizes` FontMetrics now threads through, using a stub metrics
    # that would ignore an override if _autosize_text() stopped passing
    # one explicitly.
    calls = []

    class RecordingMetrics:
        def text_width(self, text, flags=(), text_sizes=None, typeface="", lang="ja-JP"):
            calls.append(dict(text_sizes))
            return 1.0

        def line_height(self, flags=(), text_sizes=None):
            return 0.2

    doc = parse('medium = 30pt\nbox "hi" fit\n')
    resolve_layout(doc, metrics=RecordingMetrics())
    assert calls, "text_width was never called"
    assert calls[0]["medium"] == pytest.approx(30 / 72)


@pytest.mark.parametrize(
    ("flags", "expected"),
    [
        ([[], [], []], ["above", "center", "below"]),
        ([[], [], [], []], ["above2", "above", "below", "below2"]),
        ([[]] * 6, ["above3", "above2", "above", "below", "below2", "below3"]),
        ([["above"], ["above"], ["above"], []], ["above3", "above2", "above", "below"]),
        ([["below"], [], [], ["below"], []], ["below", "above2", "above", "below2", "center"]),
    ],
)
def test_assign_text_slots_has_a_slot_for_every_string(flags, expected):
    assert assign_text_slots([("t", f) for f in flags]) == expected


def test_text_with_many_strings_lays_out():
    # Issue #6: more strings than pikchr's five slots used to raise StopIteration.
    strings = " ".join(f'"s{i}" small' for i in range(20))
    for src in (f"text {strings} at (1, 1)\n", f"arrow {strings}\n"):
        shape = layout(src).shapes[0]
        assert len(shape.texts) == 20


@pytest.mark.parametrize(("first", "among"), [
    ('box "a" bold "b" fit fill red\n', 'box fit "a" bold fill red "b"\n'),
    ('arrow "yes" ljust down 0.4\n', 'arrow down 0.4 "yes" ljust\n'),
    ('box; arrow "no" above from last box.e right 1\n', 'box; arrow from last box.e right 1 "no" above\n'),
])
def test_strings_among_the_attributes_lay_out_as_strings_first(first: str, among: str):
    assert layout(first).shapes == layout(among).shapes


def test_fit_diamond_is_sized_as_its_preset_is():
    diamond, preset = (layout(f'{cls} "i % 15 == 0" fit\n').shapes[0] for cls in ("diamond", "shape diamond"))
    assert (diamond.w, diamond.h) == pytest.approx((preset.w, preset.h))


@pytest.mark.parametrize("copy", ["same as A", "width A.wid height A.ht"])
def test_a_copy_of_a_fit_diamonds_size_holds_its_text(copy: str):
    # A fit diamond used to be sized for text that doesn't wrap, so one
    # made its size without `fit` wrapped the same text.
    doc = layout(f'down\nA: diamond "i % 15 == 0" fit\nB: diamond "i % 15 == 0" {copy}\n')
    assert doc.warnings == []


def test_fit_width_is_the_widest_line_plus_margin_each_side():
    class FixedMetrics:
        def text_width(self, text, flags=(), text_sizes=None, typeface="", lang="ja-JP"):
            return 0.1 * len(text)

        def line_height(self, flags=(), text_sizes=None):
            return 0.2

    def box(src):
        return resolve_layout(parse(src), metrics=FixedMetrics()).shapes[-1]

    assert box('box "abc" "abcdef" fit\n').w == pytest.approx(0.6 + 2 * 0.1)
    assert box('box "abc" "abcdef" fit\n').text_margin == 0.1
    # Each object uses the value in effect where it is written.
    shape = box('margin = 0.25\nbox "abc" fit\n')
    assert (shape.w, shape.text_margin) == pytest.approx((0.3 + 0.5, 0.25))


def test_text_wider_than_a_fixed_size_objects_text_area_warns():
    # issue #8: the text area is the width less `margin` each side.
    class FixedMetrics:
        def text_width(self, text, flags=(), text_sizes=None, typeface="", lang="ja-JP"):
            return 0.1 * len(text)

        def line_height(self, flags=(), text_sizes=None):
            return 0.2

    def warnings(src):
        return [w.message for w in resolve_layout(parse(src), metrics=FixedMetrics()).warnings]

    # 1.0 in of text: fits in 1.2 (1.0 + 2 * 0.1), not in 1.1.
    assert warnings('box "0123456789" width 1.2\n') == []
    [w] = warnings('box "0123456789" width 1.1\n')
    assert w.startswith('box "0123456789": text overflows the usable width (1.00 in > 0.90 in)')
    assert warnings('margin = 0\nbox "0123456789" width 1.0\n') == []
    # Named by its label; a circle's text area is its inscribed square.
    [w] = warnings('C: circle "abcd" diameter 0.6\n')
    assert w.startswith("C: text overflows")
    # The warning names the object, by its label or its default name.
    [w] = resolve_layout(parse('box "0123456789" width 1.1\n'), metrics=FixedMetrics()).warnings
    assert w.objects == ("box 1",)
    # Not for `fit`, text, lines, or a string too short to wrap.
    assert warnings('box "0123456789" width 0.5 fit\n') == []
    assert warnings('text "0123456789" width 0.5\n') == []
    assert warnings('arrow "0123456789" width 0.5\n') == []
    assert warnings('circle "7" diameter 0.1\n') == []


def test_a_callout_that_doesnt_show_warns():
    def warnings(src):
        return [w.message for w in resolve_layout(parse(src)).warnings]

    [w] = warnings('N: shape callout1 "note"\n')
    assert w == ("N: callout1's box has no outline, so with no fill only its leader line shows; "
                 "give it a fill, or use borderCallout1")
    [w] = warnings('shape accentCallout3 "note"\n')
    assert "only its accent bar and leader line show; give it a fill, or use accentBorderCallout3" in w
    [w] = resolve_layout(parse('shape callout2 "note"\n')).warnings
    assert w.objects == ("shape 1",)
    # Filled, or drawn invisible, or with an outline of its own, it doesn't.
    assert warnings('shape callout1 "note" fill white\n') == []
    assert warnings('shape callout1 "note" stroke invis\n') == []
    assert warnings('shape borderCallout1 "note"\n') == []


def test_a_macro_argument_that_is_an_expression_is_one_value():
    # Issue #45: `5 - $1` with `1 + 1` is 3, not the 5 of pikchr's text.
    [box] = layout("define row { 5 - $1 }\nbox at (0, row(1 + 1))\n").shapes
    assert box.cy == pytest.approx(3)


def test_text_area_is_the_preset_text_rectangle():
    # issue #12: what PowerPoint wraps the text in, less `margin` each side.
    class FixedMetrics:
        def text_width(self, text, flags=(), text_sizes=None, typeface="", lang="ja-JP"):
            return 0.1 * len(text)

        def line_height(self, flags=(), text_sizes=None):
            return 0.2

    def warnings(src):
        return [w.message for w in resolve_layout(parse(src), metrics=FixedMetrics()).warnings]

    # A diamond's is its middle half: 0.7 in of text fits in 1.8 (0.9 - 0.2), not 1.6.
    assert warnings('diamond "abcdefg" wid 1.8 ht 0.7\n') == []
    [w] = warnings('diamond "abcdefg" wid 1.6 ht 0.7\n')
    assert "(0.70 in > 0.60 in)" in w
    # A parallelogram's leaves out a fifth at each end.
    assert warnings('shape flowChartInputOutput "abcdefgh" wid 1.7 ht 0.45\n') == []
    [w] = warnings('shape flowChartInputOutput "abcdefgh" wid 1.6 ht 0.45\n')
    assert "(0.80 in > 0.76 in)" in w
    # A rounded box's is inset by 0.29 of its corner radius.
    assert warnings('box "0123456789" width 1.2\n') == []
    [w] = warnings('box "0123456789" width 1.2 rad 0.1\n')
    assert "(1.00 in > 0.94 in)" in w


def test_fit_sizes_a_preset_for_its_text_rectangle():
    class FixedMetrics:
        def text_width(self, text, flags=(), text_sizes=None, typeface="", lang="ja-JP"):
            return 0.1 * len(text)

        def line_height(self, flags=(), text_sizes=None):
            return 0.2

    def size(src):
        shape = resolve_layout(parse(src), metrics=FixedMetrics()).shapes[-1]
        return shape.w, shape.h

    # 1.0 in of text, 0.1 in of margin each side; a line and a half tall.
    assert size('shape rect "0123456789" fit\n') == pytest.approx((1.2, 0.3))
    # The slanted ends take a fifth of the width each.
    assert size('shape flowChartInputOutput "0123456789" fit\n') == pytest.approx((2.0, 0.3))
    # The middle half, both ways.
    assert size('shape flowChartDecision "0123456789" fit\n') == pytest.approx((2.4, 0.6))


def test_above_and_below_offset_text_from_the_objects_center():
    # A single above string sits half a line up plus a quarter-line gap
    # (_TEXT_SIDE_GAP), so its bottom clears the center; a below one the
    # mirror image. The object stays centered on its `at` point and grows
    # by the offset on both sides.
    class FixedMetrics:
        def text_width(self, text, flags=(), text_sizes=None, typeface="", lang="ja-JP"):
            return 1.0

        def line_height(self, flags=(), text_sizes=None):
            return 0.2

    def shapes(text):
        return resolve_layout(parse(text), metrics=FixedMetrics()).shapes

    plain, above, below = shapes('text "p" at (0, 0)\ntext "a" above at (0, 0)\ntext "b" below at (0, 0)\n')
    assert plain.text_dy == 0.0
    assert above.text_dy == pytest.approx(0.1 + 0.05)
    assert below.text_dy == pytest.approx(-(0.1 + 0.05))
    assert (above.cx, above.cy) == (0.0, 0.0)
    assert above.h == pytest.approx(plain.h + 0.3)

    # Balanced strings (split above/below, or explicitly so) don't shift;
    # only the explicit split opens a gap between its halves -- un-flagged
    # "a" "b" is just two lines in a box.
    two_lines = shapes('box "a" "b"\n')[0]
    assert (two_lines.text_dy, two_lines.text_split) == (0.0, 0.0)
    split = shapes('text "a" above "b" below\n')[0]
    assert split.text_dy == 0.0
    assert split.text_split == pytest.approx(2 * 0.05)
    assert split.h == pytest.approx(plain.h + 0.2 + 0.1)
    # Two above strings stack both lines above the center, then the gap.
    assert shapes('text "a" above "b" above\n')[0].text_dy == pytest.approx(0.2 + 0.05)


# ---------------------------------------------------------------------------
# Template settings files (docs/spec.md SS3.8, ext)
# ---------------------------------------------------------------------------


def test_settings_file_overrides_the_prelude_and_the_program_overrides_it_in_turn():
    settings = 'medium = 12pt\nprimary = accent3\n'
    # settings > prelude...
    result = resolve_layout(parse('box "a"\n'), settings_text=settings)
    assert result.text_sizes["medium"] == pytest.approx(12 / 72)
    # ...and the program > settings.
    result2 = resolve_layout(parse('medium = 16pt\nbox "a"\n'), settings_text=settings)
    assert result2.text_sizes["medium"] == pytest.approx(16 / 72)


def test_settings_file_can_define_new_names_not_in_the_prelude():
    settings = 'warning = accent5\n'
    result = resolve_layout(parse('box fill warning\n'), settings_text=settings)
    assert result.shapes[0].fill == Color(theme_slot="accent5")


def test_settings_file_must_be_definitions_only():
    with pytest.raises(LayoutError):
        resolve_layout(parse('box\n'), settings_text='box "not allowed here"\n')


def test_layout_can_be_set_in_a_settings_file():
    result = resolve_layout(parse('box\n'), settings_text='layout = "Title Slide"\n')
    assert result.layout_name == "Title Slide"


def test_default_layout_name_is_empty():
    result = layout('box\n')
    assert result.layout_name == ""


def test_layout_cannot_be_set_in_a_program():
    with pytest.raises(LayoutError, match="settings file"):
        layout('layout = "Title Slide"\nbox\n')


def test_layout_cannot_be_set_by_a_program_even_with_a_settings_file_present():
    with pytest.raises(LayoutError, match="settings file"):
        resolve_layout(parse('layout = "Other"\nbox\n'), settings_text='layout = "Title Slide"\n')


# ---------------------------------------------------------------------------
# Preset shapes: `shape` (docs/spec.md SS3.4)
# ---------------------------------------------------------------------------


def test_shape_default_size_matches_box():
    result = layout('shape chevron "x"\n')
    box_result = layout('box "x"\n')
    shape_obj, box_obj = result.shapes[0], box_result.shapes[0]
    assert shape_obj.w == pytest.approx(box_obj.w)
    assert shape_obj.h == pytest.approx(box_obj.h)
    assert shape_obj.kind == "shape"
    assert shape_obj.preset == "chevron"


def test_shape_preset_name_is_canonicalized():
    result = layout('shape ROUNDRECT "x"\n')
    assert result.shapes[0].preset == "roundRect"


def test_unknown_preset_name_is_an_error_with_a_suggestion():
    with pytest.raises(LayoutError, match="roundRect"):
        layout('shape roundRact "x"\n')


def test_shape_supports_edges_and_same_like_box():
    result = layout('A: shape hexagon "A" width 2 height 1\n'
                     'B: shape hexagon "B" same at 4 right of A.e\n')
    a, b = result.shapes
    assert b.w == pytest.approx(a.w)
    assert b.h == pytest.approx(a.h)
    assert b.cx == pytest.approx(a.edge_point("e")[0] + 4)


# ---------------------------------------------------------------------------
# Images: `image` (docs/spec.md SS3.5)
# ---------------------------------------------------------------------------


def _make_image(dir_path: pathlib.Path, name: str = "logo.png", size: tuple[int, int] = (400, 200)) -> None:
    from PIL import Image

    Image.new("RGB", size, "white").save(dir_path / name)


def test_image_with_both_dimensions_is_stretched(tmp_path: pathlib.Path):
    _make_image(tmp_path)  # 400x200, a 2:1 aspect ratio
    result = resolve_layout(parse('image "logo.png" width 2 height 2\n'), base_dir=str(tmp_path))
    img = result.shapes[0]
    assert img.kind == "image"
    assert (img.w, img.h) == pytest.approx((2.0, 2.0))


def test_image_with_only_width_follows_aspect_ratio(tmp_path: pathlib.Path):
    _make_image(tmp_path)  # 2:1
    result = resolve_layout(parse('image "logo.png" width 2\n'), base_dir=str(tmp_path))
    img = result.shapes[0]
    assert (img.w, img.h) == pytest.approx((2.0, 1.0))


def test_image_with_only_height_follows_aspect_ratio(tmp_path: pathlib.Path):
    _make_image(tmp_path)  # 2:1
    result = resolve_layout(parse('image "logo.png" height 1\n'), base_dir=str(tmp_path))
    img = result.shapes[0]
    assert (img.w, img.h) == pytest.approx((2.0, 1.0))


def test_image_with_neither_dimension_fits_inside_the_default_box(tmp_path: pathlib.Path):
    _make_image(tmp_path)  # 2:1, wider than boxwid/boxht's 1.5:1
    result = resolve_layout(parse('image "logo.png"\n'), base_dir=str(tmp_path))
    img = result.shapes[0]
    # width-constrained: boxwid=0.75, height = 0.75 / 2.0
    assert (img.w, img.h) == pytest.approx((0.75, 0.375))


def test_image_path_resolves_relative_to_base_dir(tmp_path: pathlib.Path):
    (tmp_path / "icons").mkdir()
    _make_image(tmp_path / "icons", "db.png")
    result = resolve_layout(parse('image "icons/db.png"\n'), base_dir=str(tmp_path))
    assert result.shapes[0].image_path == str((tmp_path / "icons" / "db.png").resolve())


@pytest.mark.parametrize("path", [
    # As include's (test_parser.py, ABSOLUTE_PATHS; issue #50).
    "/etc/hostname", "~/x.png", "D:x.png", "C:\\\\x.png", "\\\\x.png", "\\\\\\\\server\\\\share\\\\x.png",
])
def test_absolute_image_path_is_an_error(tmp_path: pathlib.Path, path: str):
    with pytest.raises(LayoutError, match="image path must be relative"):
        resolve_layout(parse(f'image "{path}"\n'), base_dir=str(tmp_path))


def test_a_path_on_another_drive_is_not_within(monkeypatch):
    # As on Windows (issue #50), where os.path.commonpath() raises for two
    # paths on different drives: one isn't within the other.
    monkeypatch.setattr(os.path, "commonpath", ntpath.commonpath)
    assert not within("C:\\work", "D:\\work\\x.png")
    assert within("C:\\work", "C:\\work\\x.png")


def test_image_path_escaping_base_dir_is_an_error(tmp_path: pathlib.Path):
    with pytest.raises(LayoutError):
        resolve_layout(parse('image "../../../etc/hostname"\n'), base_dir=str(tmp_path))


def test_missing_image_file_is_an_error(tmp_path: pathlib.Path):
    with pytest.raises(LayoutError):
        resolve_layout(parse('image "nope.png"\n'), base_dir=str(tmp_path))


def _make_svg(tmp_path: pathlib.Path, name: str = "icon.svg", w: int = 400, h: int = 200) -> None:
    (tmp_path / name).write_text(
        f'<svg xmlns="http://www.w3.org/2000/svg" width="{w}" height="{h}" '
        f'viewBox="0 0 {w} {h}"><rect width="{w}" height="{h}" fill="blue"/></svg>',
        encoding="utf-8",
    )


def test_svg_with_both_dimensions_given_needs_no_rasterization(tmp_path: pathlib.Path, monkeypatch):
    # docs/spec.md SS3.5: both width and height given -> stretched, no
    # file read at all -- checked by making rsvg-convert unfindable and
    # confirming this still succeeds (an SVG with neither/one dimension
    # given, below, does need it, and is skipped if the tool isn't there).
    monkeypatch.setattr("shutil.which", lambda _name: None)
    _make_svg(tmp_path)
    result = resolve_layout(parse('image "icon.svg" width 1 height 2\n'), base_dir=str(tmp_path))
    assert (result.shapes[0].w, result.shapes[0].h) == pytest.approx((1.0, 2.0))


def test_svg_image_sizes_by_aspect_ratio_via_rasterization(tmp_path: pathlib.Path, rsvg_convert):
    _make_svg(tmp_path, w=400, h=200)  # 2:1 aspect ratio
    result = resolve_layout(parse('image "icon.svg" width 2\n'), base_dir=str(tmp_path))
    assert (result.shapes[0].w, result.shapes[0].h) == pytest.approx((2.0, 1.0))


def test_svg_image_without_rsvg_convert_is_a_clear_error(tmp_path: pathlib.Path, monkeypatch):
    monkeypatch.setattr("shutil.which", lambda _name: None)
    _make_svg(tmp_path)
    with pytest.raises(LayoutError, match="rsvg-convert"):
        resolve_layout(parse('image "icon.svg"\n'), base_dir=str(tmp_path))


def test_alt_on_a_non_image_is_an_error(tmp_path: pathlib.Path):
    with pytest.raises(LayoutError):
        resolve_layout(parse('box "x" alt "nope"\n'), base_dir=str(tmp_path))


def test_alt_text_is_captured(tmp_path: pathlib.Path):
    _make_image(tmp_path)
    result = resolve_layout(parse('image "logo.png" alt "A logo"\n'), base_dir=str(tmp_path))
    assert result.shapes[0].alt_text == "A logo"


def test_image_participates_in_positioning_like_any_object(tmp_path: pathlib.Path):
    _make_image(tmp_path)
    result = resolve_layout(
        parse('Logo: image "logo.png" width 1\nbox "Caption" at 0.2 below Logo.s\n'),
        base_dir=str(tmp_path),
    )
    logo, caption = result.shapes
    assert caption.cy == pytest.approx(logo.edge_point("s")[1] - 0.2)


@pytest.mark.parametrize("src", ['text "a" stroke red\n', '"a" stroke thick\n', "move stroke dashed\n",
                                 '[ box ] stroke red\n'])
def test_stroke_on_an_object_with_no_line_is_an_error(src: str):
    with pytest.raises(LayoutError, match="'stroke' is not valid"):
        layout(src)


def test_ljust_applies_to_every_string_of_the_object():
    shape = layout('box "a" "b" small ljust\n').shapes[0]
    assert shape.just == "ljust"
    assert all("ljust" in flags for _text, flags in shape.texts)


def test_text_ljust_at_puts_its_left_edge_at_the_point():
    left, right = layout('text "abc" ljust at (1, 0)\ntext "abc" rjust at (1, 0)\n').shapes
    assert left.cx - left.w / 2 == pytest.approx(1.0)
    assert right.cx + right.w / 2 == pytest.approx(1.0)


def test_color_is_the_text_color_and_stroke_the_line_color():
    shape = layout('box "a" color red "b" stroke blue\n').shapes[0]
    assert shape.text_colors == [Color(rgb=0xFF0000), None]
    assert shape.color == Color(rgb=0x0000FF)
    assert shape.text_color == Color(theme_slot="tx1")


def test_text_and_lines_take_the_themes_text_color_by_default():
    shape = layout('box "a"\n').shapes[0]
    assert shape.text_color == shape.color == Color(theme_slot="tx1")


@pytest.mark.parametrize("size, rad", [
    ("", 0.015), ("rad 0.2", 0.2), ("radius 250%", 0.0375), ("diameter 0.1", 0.05),
    ("wid 0.5", 0.25), ("ht 0.2", 0.1),
])
def test_a_dot_is_as_big_as_its_radius_and_stays_round(size: str, rad: float):
    # Issue #68: as pikchr's, a dot's radius is its size; and as a circle's, its width or height is too.
    shape = layout(f"dot {size}\n").shapes[0]
    assert (shape.rad, shape.w, shape.h) == pytest.approx((rad, 2 * rad, 2 * rad))


def test_dot_is_filled_with_the_default_stroke_color_unless_filled():
    plain, stroked, filled = layout("dot\ndot stroke red\ndot fill blue\n").shapes
    assert plain.fill == plain.color
    assert stroked.fill == plain.color and stroked.color != plain.color
    assert filled.fill != plain.color


def test_a_variable_named_like_a_point_lays_out_beside_the_point():
    # issue #47: `w` is a variable, `A.w` a point
    result = layout("w = 0.5\nA: box at (0, 0)\nB: box with .e at A.w - (w, 0)\n")
    a, b = result.shapes[0], result.shapes[1]
    assert b.cx + b.w / 2 == pytest.approx(a.cx - a.w / 2 - 0.5)


# ---------------------------------------------------------------------------
# aligned: a straight line's labels turned to its direction (issue #54)
# ---------------------------------------------------------------------------


@pytest.mark.parametrize(("to", "angle"), [
    ("(1, 0)", 0.0), ("(1, 1)", 45.0), ("(-1, 0)", 0.0), ("(0, 1)", 90.0), ("(0, -1)", 90.0),
    ("(-1, -1)", 45.0), ("(-1, 1)", -45.0), ("(1, -1)", -45.0),
])
def test_an_aligned_lines_labels_turn_to_its_direction_never_upside_down(to: str, angle: float):
    from pikslide.pik.layout import label_angle

    line = layout(f'line "a" from (0, 0) to {to} aligned\n').shapes[0]
    assert label_angle(line) == pytest.approx(angle)


def test_a_line_that_isnt_aligned_has_level_labels():
    from pikslide.pik.layout import label_angle

    assert label_angle(layout('line "a" from (0, 0) to (1, 1)\n').shapes[0]) == 0.0


@pytest.mark.parametrize(("src", "message"), [
    ('box "a" aligned\n', "it's only valid on a line, an arrow or a move, not a box"),
    ('arc "a" aligned\n', "not an arc"),
    ('spline "a" right then up aligned\n', "not a spline"),
    ('line "a" right then up aligned\n', "this one has 2 segments"),
    ('line "a" right then up then left close aligned\n', "this one has 4 segments"),
])
def test_aligned_on_anything_but_a_straight_line_is_an_error(src: str, message: str):
    with pytest.raises(LayoutError, match=re.escape(message)):
        layout(src)


# ---------------------------------------------------------------------------
# An oval is a pill (issue #52)
# ---------------------------------------------------------------------------


def test_an_oval_is_a_roundrect_with_half_its_shorter_side_for_a_radius():
    from pikslide.pik.layout import preset_of

    plain, wide, tall = layout("oval\noval wid 2 ht 0.4\noval wid 0.4 ht 1\n").shapes
    assert [preset_of(o) for o in (plain, wide, tall)] == ["roundRect"] * 3
    assert (plain.rad, wide.rad, tall.rad) == (pytest.approx(0.25), pytest.approx(0.2), pytest.approx(0.2))


def test_an_ovals_points_are_a_boxs_with_that_radius():
    oval = layout("O: oval wid 2 ht 1 at (0, 0)\n").shapes[0]
    # .ne on the right end's half circle, at 45 degrees from its center
    r = 0.5
    assert oval.offset("ne") == (pytest.approx(1 - r + r * math.sqrt(0.5)), pytest.approx(r * math.sqrt(0.5)))
    assert oval.offset("e") == (pytest.approx(1.0), pytest.approx(0.0))


def test_chop_ends_a_line_at_the_ovals_compass_point_facing_it():
    result = layout("O: oval wid 2 ht 1 at (0, 0)\narrow from (3, 3) to O chop\n")
    end = result.shapes[1].path[-1]
    r = 0.5
    assert end == (pytest.approx(1 - r + r * math.sqrt(0.5)), pytest.approx(r * math.sqrt(0.5)))


def test_fit_makes_an_ovals_text_rectangle_hold_its_text():
    from pikslide.pik.layout import _text_area_width

    oval = layout('oval "Start here" fit\n').shapes[0]
    assert oval.rad == pytest.approx(min(oval.w, oval.h) / 2)
    same = layout(f'oval "Start here" wid {oval.w} ht {oval.h}\n')
    assert same.warnings == []  # the same size without fit holds it too
    assert _text_area_width(same.shapes[0]) > 0


@pytest.mark.parametrize("attr", ["radius 0.1", "diameter 0.2"])
def test_an_ovals_radius_is_its_own(attr: str):
    with pytest.raises(LayoutError, match=re.escape("on an oval: its ends are always half circles")):
        layout(f"oval {attr}\n")


@pytest.mark.parametrize("src, message", [
    ('line "a" top', "'top' sets an object's text at its top: it's only valid on an object with text in it"),
    ('dot bottom', "'bottom' sets an object's text at its bottom"),
    ('[ box ] top', "not a block"),
    ('move top', "not a move"),
    ('box "a" vertical top', "'top' doesn't apply to vertical text"),
    ('box "a" above bottom', "'above' and 'below' place text from the object's center"),
    ('box top "a" below', "'above' and 'below' place text from the object's center"),
])
def test_top_and_bottom_errors(src, message):
    with pytest.raises(LayoutError, match=re.escape(message)):
        layout(src + "\n")


def test_top_and_bottom_leave_an_objects_size_alone():
    for src in ('box "a" "b" {} fit', 'text "a" {}', 'box "one two three" {} wrap width 0.6', 'box "a" {}'):
        sizes = {(s.w, s.h) for name in ("", "top", "bottom") for s in layout(src.format(name) + "\n").shapes}
        assert len(sizes) == 1


# ---------------------------------------------------------------------------
# Lists: bullet and number (issue #118)
# ---------------------------------------------------------------------------


def _marks(src: str) -> list[str | None]:
    result = layout(src + "\n")
    return [indent.mark for indent in string_indents(_Flat(), result.shapes[0])]


class _Flat:
    """0.1 inch to a character, whatever its size."""

    def text_width(self, text, flags=(), text_sizes=None, typeface="", lang=""):
        return 0.1 * len(text)

    def line_height(self, flags=(), text_sizes=None):
        return 0.2


def _numbered(*marks: str) -> str:
    return "box " + " ".join('"x" ' + mark for mark in marks) + " ljust"


@pytest.mark.parametrize("marks, numbers", [
    # Each as PowerPoint counts them (checked).
    (["number", "number", "", "number"], ["1.", "2.", None, "1."]),
    (["number", "number level 2", "number level 2", "number", "number level 2"], ["1.", "1.", "2.", "2.", "1."]),
    (["number", "number paren", "number paren", "number"], ["1.", "1)", "2)", "1."]),
    (["number", "bullet", "number"], ["1.", "", "1."]),
    (["number", "bullet level 2", "number"], ["1.", "", "2."]),
    (["number level 2", "number", "number level 2"], ["1.", "1.", "1."]),
])
def test_numbers_are_counted_as_powerpoint_counts_them(marks, numbers):
    assert _marks(_numbered(*marks)) == numbers


def test_an_item_with_no_text_has_no_mark_and_is_not_counted():
    assert _marks('box "a" number "" number "b" number "" bullet "c" number ljust') == ["1.", None, "2.", None, "1."]


@pytest.mark.parametrize("kind, n, text", [
    ("circled", 20, "\u2473"), ("circled", 21, "21"), ("alpha", 26, "z."), ("alpha", 28, "bb."),
    ("roman", 9, "ix."), ("roman", 14, "xiv."),
])
def test_numbers_are_written_as_powerpoint_writes_them(kind, n, text):
    assert _marks(_numbered(*[f"number {kind}"] * n))[-1] == text


@pytest.mark.parametrize("mark, medium, points", [
    # In proportion to the text (issue #122), a level below no other a bullet's indent.
    ("bullet", 10, (0, 9.5)), ("number", 10, (0, 12.9)), ("bullet", 20, (0, 19)),
    ("bullet level 3", 10, (19, 28.5)), ("number level 5", 10, (38, 50.9)),
])
def test_an_item_is_indented_by_its_level_and_its_texts_size(mark, medium, points):
    shape = layout(f'medium = {medium}pt; box "x" {mark} ljust\n').shapes[0]
    [indent] = string_indents(_Flat(), shape)
    assert (indent.left * 72, indent.rest * 72) == pytest.approx(points)


@pytest.mark.parametrize("items, lefts", [
    # Each mark under the text of the item it is below (issue #122).
    (["bullet", "bullet level 2", "number level 2", "bullet level 3", "bullet level 2", "bullet"],
     [0, 9.5, 9.5, 22.4, 9.5, 0]),
    (["number", "bullet level 2", "bullet level 2"], [0, 12.9, 12.9]),
    (["bullet", "bullet level 3"], [0, 19]),  # a level left out
    (["number", "", "bullet level 2"], [0, 0, 9.5]),  # not below what a string with no mark ends
])
def test_a_deeper_items_mark_is_under_the_text_above_it(items, lefts):
    shape = layout("medium = 10pt; " + _numbered(*items) + "\n").shapes[0]
    assert [indent.left * 72 for indent in string_indents(_Flat(), shape)] == pytest.approx(lefts)


def test_fit_and_wrap_make_room_for_a_lists_indent():
    plain, item = (resolve_layout(parse(f'box "0123456789" {mark} ljust fit\n'), metrics=_Flat()).shapes[0]
                   for mark in ("", "bullet level 2"))
    assert item.w - plain.w == pytest.approx(2 * 0.95 * 10.5 / 72) and item.h == pytest.approx(plain.h)
    # 1.8 less the indent, 0.139, holds 16 characters of 20.
    plain, item = (resolve_layout(parse(f'box "{"0" * 18}" {mark} ljust wrap width 2\n'), metrics=_Flat()).shapes[0]
                   for mark in ("", "bullet"))
    assert item.h - plain.h == pytest.approx(0.2)


def test_a_number_too_wide_for_its_indent_has_its_text_right_after_it():
    # At 12 pt, an indent of 0.215 in, and 0.1 in to a character.
    shape = layout('medium = 12pt; box "x" number ljust\n').shapes[0]
    narrow, = string_indents(_Flat(), shape)
    assert narrow.first == narrow.rest == pytest.approx(0.215)
    shape = layout("medium = 12pt; " + _numbered(*["number roman"] * 8) + "\n").shapes[0]
    wide = string_indents(_Flat(), shape)[-1]  # viii.
    assert (wide.first, wide.rest) == pytest.approx((0.5, 0.215))


@pytest.mark.parametrize("src, message", [
    ('line right "a" bullet', "'bullet' is only valid on a string of an object with text in it"),
    ('line "a" bullet', "'bullet' is only valid on a string of an object with text in it"),
    ('line "a" number paren', "'number' is only valid on a string of an object with text in it"),
    ('box "a" bullet vertical', "'bullet' doesn't apply to vertical text"),
    ('box "a" number "b" above', "'above' and 'below' don't go with 'number'"),
])
def test_list_errors(src, message):
    with pytest.raises(LayoutError, match=re.escape(message)):
        layout(src + "\n")


def test_a_list_with_no_ljust_is_a_warning():
    assert layout('B: box "a" bullet "b" bullet ljust fit\n').warnings == []
    [warning] = layout('B: box "a" bullet "b" bullet fit\n').warnings
    assert warning.message == "B: a list's items are centered, so their bullets don't line up; add ljust"
    [warning] = layout('B: box "a" number rjust fit\n').warnings
    assert warning.message.endswith("are right-aligned, so their numbers don't line up; add ljust, not rjust")


def test_a_list_item_too_wide_with_its_indent_is_a_warning():
    src = 'B: box "0123456789" {} ljust width 1.3\n'
    assert resolve_layout(parse(src.format("")), metrics=_Flat()).warnings == []
    [warning] = resolve_layout(parse(src.format("bullet")), metrics=_Flat()).warnings
    assert "text overflows the usable width (1.14 in > 1.10 in)" in warning.message


def test_a_transparent_fill_keeps_its_color():
    # Issue #119: in either order, through a variable, by default, and copied by `same`.
    src = ("glass = accent1 transparent 30%\nbox fill accent1 lighter 40% transparent 30%\nbox fill glass lighter 40%\n"
           "box same\nfill = glass; box\nbox fill accent1 transparent 0%\n")
    soft = Color(theme_slot="accent1", lum_mod=0.6, lum_off=0.4, transparency=0.3)
    assert [shape.fill for shape in layout(src).shapes] == [
        soft, soft, soft, Color(theme_slot="accent1", transparency=0.3), Color(theme_slot="accent1")]


@pytest.mark.parametrize("src, message", [
    ("box stroke red transparent 50%", "'transparent' is only for a fill, not a line or an outline"),
    ("glass = red transparent 50%; line stroke glass", "'transparent' is only for a fill, not a line or an outline"),
    ("stroke = red transparent 50%", "'transparent' is only for a fill, not a line or an outline"),
    ('box "a" color red transparent 50%', "'transparent' is only for a fill, not text"),
    ("color = red transparent 50%", "'transparent' is only for a fill, not text"),
    ("A: box fill red transparent 50%; box stroke A.fill", "'transparent' is only for a fill"),
    ("box fill red transparent 101%", "'transparent 101%': from 0% (opaque) to 100% (can't be seen)"),
    ("box fill red transparent -1%", "'transparent -1%'"),
    ("box fill none transparent 50%", "'transparent' requires a color, not no color"),
])
def test_transparent_errors(src, message):
    with pytest.raises(LayoutError, match=re.escape(message)):
        layout(src + "\n")
