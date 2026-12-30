"""Resolve a parsed pik AST (:mod:`pikslide.pik.ast`) into concrete 2-D geometry.

Covers default object sizes, current-direction sequential placement,
``at``/``with``/``from``/``to``/``then``/``go``/``same``/``chop``, and
box/ellipse/diamond edge geometry. An arc and a spline are curves (see
`arc_control_point()` and `spline_curves()`). Deliberately left out, in
line with a "good enough for common diagrams" scope:

- "fit" text sizing defaults to an estimate from charwid/charht constants;
  pass a real `FontMetrics` (e.g. pptx_writer's Pillow-backed one) to
  `resolve_layout()` for sizing that tracks actual text content instead of
  a flat per-character guess,
- name resolution is a simplified scope-chain search.

`chop` ends a line where it crosses the outline of a circle or an
ellipse, but on any other object at the compass point facing the line
(chop_point()): a place a diagram can name (`A.ne`), on a box's or an
oval's outline, not where the line crosses a diamond's, a cylinder's or a
preset's outline. That is meant
(issue #41), not left out: a line that should end on such an outline
attaches to it (`attach`), at a connection site its preset puts there.

All coordinates are inches, with y pointing *up* --
callers producing screen/slide coordinates (y-down) must flip y.
"""

from __future__ import annotations

import difflib
import itertools
import math
import os
import re
from collections.abc import Iterator
from dataclasses import dataclass, field, replace
from functools import lru_cache, wraps
from importlib import resources
from typing import NamedTuple, Protocol

from . import ast
from .parser import parse
from .paths import is_absolute, within
from .preset_text_rects import ADJUST_VALUES
from .elbow import route as _elbow_route
from .text_area import connection_sites as _connection_sites
from .text_area import fit_size, text_rect


class FontMetrics(Protocol):
    """Real text measurement for _autosize_text(), pluggable per renderer
    so a fitted object's size tracks the font that will actually draw it
    rather than a flat per-character estimate. `flags` are a text item's
    position/style flags (see ast.TextAttribute) -- only "big"/"small"
    matter here, for the font-size step they apply.

    `text_sizes`, if given, is the small/medium/large (inches) to measure
    with -- the *object's own* `Shape.text_sizes` (docs/spec.md SS3.3,
    ext), not necessarily this metrics' own default, so a `medium`/etc.
    override elsewhere in the document doesn't retroactively change how
    an already-`fit` object was measured. `None` (the default, for a
    caller with no particular object in mind) falls back to whatever this
    metrics implementation would otherwise use."""

    def text_width(
        self, text: str, flags: list[str] = (), text_sizes: dict[str, float] | None = None, typeface: str = "",
        lang: str = "ja-JP",
    ) -> float:
        """Width, in inches, of one line of `text` itself, at this flags'
        size -- no margin (that's `margin`, added by _autosize_text()).
        `typeface` is the object's own `Shape.typeface`: a literal family
        to measure with, or empty for the theme's font; `lang` its
        `Shape.lang`, which picks the theme's East Asian font for East
        Asian text with no kana or Hangul."""
        ...

    def line_height(self, flags: list[str] = (), text_sizes: dict[str, float] | None = None) -> float:
        """Height, in inches, of one line of text at this flags' size: how
        far apart the renderer sets one line from the next, not the size
        of the text itself (PowerPoint's are 1.2 times that)."""
        ...


class ImageMetrics(Protocol):
    """Real image-dimension reading, for `image`'s aspect-ratio sizing
    (docs/spec.md SS3.5) -- pluggable per renderer, the same way
    FontMetrics is. Unlike text, there is no sensible flat estimate for an
    image's aspect ratio without reading the file, so unlike
    `_ApproxMetrics`, the default implementation (`_PILImageMetrics`,
    below) does read it, with Pillow (already a hard dependency)."""

    def size(self, path: str) -> tuple[float, float]:
        """The image's natural (width, height) -- any consistent unit,
        since only their ratio is used. `path` is already resolved
        (absolute)."""
        ...


class _PILImageMetrics:
    """Default ImageMetrics: opens the file directly with Pillow -- or,
    for an SVG (docs/spec.md SS3.5), rasterizes it first (`rasterize_svg`),
    since Pillow itself can't read an SVG's dimensions."""

    def size(self, path: str) -> tuple[float, float]:
        from io import BytesIO

        from PIL import Image

        if path.lower().endswith(".svg"):
            with Image.open(BytesIO(rasterize_svg(path))) as img:
                return float(img.width), float(img.height)
        with Image.open(path) as img:
            return float(img.width), float(img.height)


N, NE, E, SE, S, SW, W, NW, C, END, START = "n", "ne", "e", "se", "s", "sw", "w", "nw", "c", "end", "start"

DIR_RIGHT, DIR_DOWN, DIR_LEFT, DIR_UP = 0, 1, 2, 3
_DIR_CODE = {"right": DIR_RIGHT, "down": DIR_DOWN, "left": DIR_LEFT, "up": DIR_UP}
_OPPOSITE_EDGE = {DIR_RIGHT: W, DIR_LEFT: E, DIR_UP: S, DIR_DOWN: N}
_HEADING_ANGLE = {N: 0.0, NE: 45.0, E: 90.0, SE: 135.0, S: 180.0, SW: 225.0, W: 270.0, NW: 315.0, C: 0.0}

ELLIPSE_LIKE = {"circle", "ellipse"}
LINE_LIKE = {"line", "arrow", "spline", "arc", "move"}
NOT_RENDERED = {"move", "point"}  # pseudo-objects: real for placement/naming, never drawn


# ---------------------------------------------------------------------------
# Values: pikslide's color type (docs/spec.md SS2, SS3.3)
#
# A pikslide value is a plain float (a length or other number), a Color
# (below), or a str (docs/grammar.md, Colors: "A variable can also hold a
# string"). A color is a value of its own type: never produced
# by arithmetic, and never itself usable in arithmetic (see _as_number()).
# ---------------------------------------------------------------------------

# The OOXML `schemeClr val="..."` values a shape can reference (checked
# against a real theme part; see docs/spec.md SS3.3). Note these are the
# *reference* names, not the `<a:clrScheme>` element names a theme is
# *defined* with (`dk1`/`lt1`/`dk2`/`lt2`): the default `<a:clrMap>` maps
# `tx1`->`dk1`, `bg1`->`lt1`, `tx2`->`dk2`, `bg2`->`lt2`, so a fill uses
# `tx1`/`bg1`/`tx2`/`bg2`, never `dk1`/`lt1`/`dk2`/`lt2` directly. Matched
# case-insensitively.
THEME_SLOTS = {
    "tx1": "tx1", "bg1": "bg1", "tx2": "tx2", "bg2": "bg2",
    "accent1": "accent1", "accent2": "accent2", "accent3": "accent3",
    "accent4": "accent4", "accent5": "accent5", "accent6": "accent6",
    "hlink": "hlink", "folhlink": "folHlink",
}

# `shape preset-name` (docs/spec.md SS3.4): every OOXML preset geometry
# (ECMA-376 ST_ShapeType) python-pptx knows -- checked against
# python-pptx 1.0.2's own MSO_SHAPE table (177 distinct names, excluding
# MSO_SHAPE.MIXED, which is not a real preset). Keyed lowercase for
# case-insensitive matching; values are the canonical `prst` spelling
# pptx_writer.py passes to python-pptx.
_PRESET_NAME_LIST = [
    "accentBorderCallout1", "accentBorderCallout2", "accentBorderCallout3", "accentCallout1",
    "accentCallout2", "accentCallout3", "actionButtonBackPrevious", "actionButtonBeginning",
    "actionButtonBlank", "actionButtonDocument", "actionButtonEnd", "actionButtonForwardNext",
    "actionButtonHelp", "actionButtonHome", "actionButtonInformation", "actionButtonMovie",
    "actionButtonReturn", "actionButtonSound", "arc", "bentArrow", "bentUpArrow", "bevel",
    "blockArc", "borderCallout1", "borderCallout2", "borderCallout3", "bracePair",
    "bracketPair", "callout1", "callout2", "callout3", "can", "chartPlus", "chartStar",
    "chartX", "chevron", "chord", "circularArrow", "cloud", "cloudCallout", "corner",
    "cornerTabs", "cube", "curvedDownArrow", "curvedLeftArrow", "curvedRightArrow",
    "curvedUpArrow", "decagon", "diagStripe", "diamond", "dodecagon", "donut", "doubleWave",
    "downArrow", "downArrowCallout", "ellipse", "ellipseRibbon", "ellipseRibbon2",
    "flowChartAlternateProcess", "flowChartCollate", "flowChartConnector", "flowChartDecision",
    "flowChartDelay", "flowChartDisplay", "flowChartDocument", "flowChartExtract",
    "flowChartInputOutput", "flowChartInternalStorage", "flowChartMagneticDisk",
    "flowChartMagneticDrum", "flowChartMagneticTape", "flowChartManualInput",
    "flowChartManualOperation", "flowChartMerge", "flowChartMultidocument",
    "flowChartOfflineStorage", "flowChartOffpageConnector", "flowChartOnlineStorage",
    "flowChartOr", "flowChartPredefinedProcess", "flowChartPreparation", "flowChartProcess",
    "flowChartPunchedCard", "flowChartPunchedTape", "flowChartSort",
    "flowChartSummingJunction", "flowChartTerminator", "foldedCorner", "frame", "funnel",
    "gear6", "gear9", "halfFrame", "heart", "heptagon", "hexagon", "homePlate",
    "horizontalScroll", "irregularSeal1", "irregularSeal2", "leftArrow", "leftArrowCallout",
    "leftBrace", "leftBracket", "leftCircularArrow", "leftRightArrow", "leftRightArrowCallout",
    "leftRightCircularArrow", "leftRightRibbon", "leftRightUpArrow", "leftUpArrow",
    "lightningBolt", "lineInv", "mathDivide", "mathEqual", "mathMinus", "mathMultiply",
    "mathNotEqual", "mathPlus", "moon", "noSmoking", "nonIsoscelesTrapezoid",
    "notchedRightArrow", "octagon", "parallelogram", "pentagon", "pie", "pieWedge", "plaque",
    "plaqueTabs", "plus", "quadArrow", "quadArrowCallout", "rect", "ribbon", "ribbon2",
    "rightArrow", "rightArrowCallout", "rightBrace", "rightBracket", "round1Rect",
    "round2DiagRect", "round2SameRect", "roundRect", "rtTriangle", "smileyFace", "snip1Rect",
    "snip2DiagRect", "snip2SameRect", "snipRoundRect", "squareTabs", "star10", "star12",
    "star16", "star24", "star32", "star4", "star5", "star6", "star7", "star8",
    "stripedRightArrow", "sun", "swooshArrow", "teardrop", "trapezoid", "triangle", "upArrow",
    "upArrowCallout", "upDownArrow", "upDownArrowCallout", "uturnArrow", "verticalScroll",
    "wave", "wedgeEllipseCallout", "wedgeRectCallout", "wedgeRoundRectCallout",
]
PRESET_NAMES = {name.lower(): name for name in _PRESET_NAME_LIST}


@dataclass(frozen=True)
class Color:
    """A color value: either a literal RGB, or a reference to a theme
    slot (docs/spec.md SS3.3) -- kept symbolic, never resolved to RGB here,
    so a renderer can emit `schemeClr` and the color stays linked to
    whatever theme the diagram lands in. Exactly one of `rgb`/`theme_slot`
    is set. `lum_mod`/`lum_off` (0..1, 1.0/0.0 = no change) are PowerPoint's
    own "Lighter N%"/"Darker N%" transform, from a `lighter`/`darker`
    modifier (docs/grammar.md, Colors) -- applicable to either kind of
    color. A later `lighter`/`darker` on the same base *replaces* these
    rather than compounding them, matching PowerPoint's own color-swatch
    picker (one adjustment level, not a stack of them). `transparency`
    (0..1), from a `transparent` modifier (issue #119), is PowerPoint's
    own, and only a fill's: see _as_opaque()."""

    rgb: int | None = None
    theme_slot: str | None = None
    lum_mod: float = 1.0
    lum_off: float = 0.0
    transparency: float = 0.0


PikValue = float | Color | str


def _as_number(value: PikValue, what: str = "a numeric value") -> float:
    """Unwrap a value expected to be a plain number, e.g. for arithmetic or
    a size (docs/spec.md SS3.3: "arithmetic on a color is an error")."""
    if isinstance(value, (int, float)):
        return float(value)
    kind = "color" if isinstance(value, Color) else "string"
    raise LayoutError(f"expected {what}, got a {kind}")


def _as_string(value: PikValue, what: str = "a string value") -> str:
    """Unwrap a value expected to be a string, e.g. `typeface` (docs/spec.md
    SS3.3/SS3.8)."""
    if isinstance(value, str):
        return value
    kind = "a color" if isinstance(value, Color) else "a number"
    raise LayoutError(f"expected {what}, got {kind}")


def _as_lang(value: PikValue) -> str:
    """The `lang` variable (docs/spec.md SS3.3): the language of East Asian
    text with no kana or Hangul, a Chinese, Japanese or Korean language
    tag such as "zh-CN"."""
    lang = _as_string(value, "lang")
    if lang.split("-")[0].lower() not in ("ja", "zh", "ko"):
        raise LayoutError(f'lang is a Chinese, Japanese or Korean language tag, such as "zh-CN", not {lang!r}')
    return lang


def _as_color(value: PikValue | None) -> Color | None:
    """Coerce a value to what `fill`/`color` hold: a Color, or None for
    "no color". A bare number is accepted as a legacy RGB color; a string
    cannot be a color."""
    if value is None or isinstance(value, Color):
        return value
    if isinstance(value, str):
        raise LayoutError("a string cannot be used as a color")
    n = int(value)
    return None if n < 0 else Color(rgb=n)


# The colors that aren't a fill, by the variable that sets each.
_NOT_FILLS = {"stroke": "a line or an outline", "color": "text"}


def _as_opaque(value: PikValue | None, what: str) -> Color | None:
    """_as_color() for what isn't a fill, `what`: a transparent color, one
    a variable holds too, is an error there (issue #119)."""
    color = _as_color(value)
    if color is not None and color.transparency:
        raise LayoutError(f"'transparent' is only for a fill, not {what}")
    return color


def assign_text_slots(texts: list[tuple[str, list[str]]]) -> list[str]:
    """Decide, for each text item that
    has no explicit above/below/center flag, which vertical slot it goes
    in -- e.g. two un-flagged texts split "above" / "below" the object's
    reference point/line, not both centered on it.

    Slots are "center", then "above", "above2", "above3", ... going up and
    "below", "below2", ... going down (slot_step()); as many as the texts
    need, so there is no limit on how many strings an object carries. Up
    to five texts get pikchr's own five slots, above2 through below2."""
    n = len(texts)
    if n == 0:
        return []

    slots: list[str | None] = []
    for _text, flags in texts:
        if "above" in flags:
            slots.append("above")
        elif "below" in flags:
            slots.append("below")
        elif "center" in flags:
            slots.append("center")
        else:
            slots.append(None)

    if n == 1:
        return [slots[0] or "center"]

    # Stack explicit above strings upwards from the last one, and below
    # strings downwards from the first, so none share a slot.
    k = 0
    for i in range(n - 1, -1, -1):
        if slots[i] == "above":
            k += 1
            slots[i] = _slot_name("above", k)
    k = 0
    for i in range(n):
        if slots[i] == "below":
            k += 1
            slots[i] = _slot_name("below", k)

    used = {s for s in slots if s is not None}
    # n // 2 slots each side, plus center when n is odd: n in all, so
    # at least as many free ones as un-flagged texts.
    half = n // 2
    free = [_slot_name("above", k) for k in range(half, 0, -1)]
    if n % 2 != 0:
        free.append("center")
    free += [_slot_name("below", k) for k in range(1, half + 1)]
    free = [s for s in free if s == "center" or s not in used]

    it = iter(free)
    return [s if s is not None else next(it) for s in slots]


def _slot_name(side: str, k: int) -> str:
    return side if k == 1 else f"{side}{k}"


def slot_step(slot: str) -> int:
    """A text slot's offset in line-steps, positive = up: 0 for "center",
    1 for "above", 2 for "above2", -1 for "below", and so on."""
    if slot == "center":
        return 0
    side, k = slot[:5], int(slot[5:] or 1)
    return k if side == "above" else -k


class LayoutError(Exception):
    """A diagram that can't be laid out (docs/spec.md SS5). Once the layout
    knows it, `where` is where in the source the statement, name or
    expression it is about starts (ast.Where), and `line`, `pos` and
    `file` are its, as a PikSyntaxError has them; all None for an error
    about no one place in the source, such as a template's."""

    text = ""
    """A PikSyntaxError's token near the error: a layout error has none."""

    def __init__(self, message: str, where: ast.Where | None = None):
        super().__init__(message)
        self.message = message
        self.where = where

    @property
    def line(self) -> int | None:
        return self.where.line if self.where else None

    @property
    def pos(self) -> int | None:
        return self.where.pos if self.where else None

    @property
    def file(self) -> str | None:
        return self.where.file if self.where else None


def _locate(err: LayoutError, node) -> None:
    """Say that `err` is about `node`, a tree node or a Shape, unless
    something inside it already said where."""
    if err.where is None:
        err.where = getattr(node, "where", None)


def _locating(fn):
    """`fn`, whose errors are about its first argument, a tree node."""

    @wraps(fn)
    def locating(node, *args, **kwargs):
        try:
            return fn(node, *args, **kwargs)
        except LayoutError as e:
            _locate(e, node)
            raise

    return locating


@dataclass(frozen=True)
class LayoutWarning:
    """A problem with the diagram that didn't stop layout, and the objects
    it is about, by their names (Shape.name): what --check's JSON gives a
    tool to find them by in its object list."""

    message: str
    objects: tuple[str, ...] = ()

    def __str__(self) -> str:
        return self.message


# ---------------------------------------------------------------------------
# Shape: the resolved, renderer-facing geometry for one object
# ---------------------------------------------------------------------------


@dataclass
class Shape:
    kind: str
    name: str | None
    cx: float
    cy: float
    w: float
    h: float
    rad: float = 0.0
    sw: float = 0.015
    dashed: float = 0.0
    dotted: float = 0.0
    fill: Color | None = None
    color: Color | None = None
    """The line/outline color (`stroke`, docs/spec.md SS3.1)."""
    text_color: Color | None = None
    """The color of a string with no `color` of its own."""
    larrow: bool = False
    rarrow: bool = False
    start_head: tuple[str, str | None] | None = None
    end_head: tuple[str, str | None] | None = None
    """`start KIND [SIZE]` and `end KIND [SIZE]` (issue #36), over what
    `larrow` and `rarrow` give: see arrowheads()."""
    cw: bool = False
    """Which way an arc turns: clockwise, or (the default, as in pikchr)
    counterclockwise."""
    closed: bool = False
    texts: list[tuple[str, list[str]]] = field(default_factory=list)
    text_colors: list[Color | None] = field(default_factory=list)
    """Each of `.texts`' own `color` (index for index), or None for
    `.text_color`; see string_color()."""
    text_links: list[str | None] = field(default_factory=list)
    """Each of `.texts`' own `href` (index for index), or None for a
    string that links nowhere (issue #91); see string_link()."""
    text_marks: list[ast.ListMark | None] = field(default_factory=list)
    """Each of `.texts`' own bullet or number (index for index), or None
    for a string that is no item of a list; see string_indents()."""
    link: str | None = None
    """`link` (issue #91): where the object links to, as a click target in
    a slide show. A block's goes to each object drawn in it that has none
    of its own (_hand_down_links())."""
    link_owner: "Shape | None" = field(default=None, compare=False, repr=False)
    """The block whose `link` the object's is, when the block handed it
    down; None for its own (written_links())."""
    just: str | None = None
    """`ljust`/`rjust` (docs/spec.md SS3.1), for all of `.texts` at once;
    also present in each text's own flags, for a renderer's alignment."""
    path: list[tuple[float, float]] | None = None
    enter: tuple[float, float] = (0.0, 0.0)
    exit: tuple[float, float] = (0.0, 0.0)
    in_dir: int = DIR_RIGHT
    out_dir: int = DIR_RIGHT
    sublist: list["Shape"] = field(default_factory=list)
    sublist_names: dict[str, "Shape"] = field(default_factory=dict)
    preset: str | None = None
    """The OOXML preset name (docs/spec.md SS3.4), when `kind == "shape"`."""
    adjust: dict[str, float] = field(default_factory=dict)
    """A preset's adjust values that aren't its defaults, by guide name
    (`adj1`, ...), as OOXML writes them, 100000 for 1 (issue #20): from
    `adjust`, and from `handles` and `tip` once the shape is laid out
    (_resolve_handles())."""
    handles: dict[str, tuple[float, bool]] = field(default_factory=dict, compare=False, repr=False)
    """`adjust` by a name pikslide gives a handle (`head.length`), as
    given: its value, and whether that is a percentage."""
    tip: tuple[float, float] | None = field(default=None, compare=False, repr=False)
    """Where a callout points (`tip at`), as given."""
    rotate: float = 0.0
    """`rotate` (issue #26): degrees clockwise, 0 to 360, that a preset
    shape is turned about its center. Its w and h are then the box it is
    drawn in, which its edges and where it goes follow, and `drawn` its
    own size. See turn()."""
    drawn: tuple[float, float] | None = None
    """A turned shape's own width and height, unturned, as `wid` and `ht`
    set them and PowerPoint's size boxes show them (drawn_size()); None
    when it isn't turned."""
    flip_h: bool = False
    flip_v: bool = False
    """`flipH`, `flipV` (issue #26): a preset shape mirrored in its box."""
    image_path: str | None = None
    """Resolved (absolute) path to the picture file, when `kind == "image"`
    (docs/spec.md SS3.5)."""
    alt_text: str | None = None
    """An image's accessibility description, from `alt STRING`."""
    text_sizes: dict[str, float] = field(default_factory=dict)
    """`small`/`medium`/`large` (inches) as they stood when *this* object
    was written (docs/spec.md SS3.3, ext), captured once in
    `_layout_object()` before its own attributes are applied -- since an
    object's own attributes can never themselves reassign these (that
    needs a separate top-level `AssignStatement`, never nested inside an
    object's attribute list), any point during this object's own
    processing gives the same answer. A renderer draws this object's own
    text at *these* sizes, not `LayoutResult.text_sizes` (the document's
    final ones): `box "a" small\\nsmall = 20pt\\nbox "b" small` renders
    "a" at 9pt and "b" at 20pt, not both at 20pt (checked -- this was the
    bug before this field existed)."""
    typeface: str = ""
    """Like `text_sizes`, but for the `typeface` variable (docs/spec.md
    SS3.3): this object's own text renders in the family that was in
    effect when it was written, not the document's final one."""
    lang: str = "ja-JP"
    """Like `typeface`, but for the `lang` variable (docs/spec.md SS3.3):
    the language of this object's East Asian text with no kana or Hangul,
    which the renderer marks it with, picking the theme's East Asian font."""
    text_margin: float = 0.0
    """Like `text_sizes`, but for `margin` (docs/spec.md SS3.3): the
    space between the text and the object's left and right sides."""
    text_vmargin: float = 0.0
    """Like `text_margin`, but for `vmargin`: the space between the text
    and the object's top and bottom."""
    label_width: float = 0.0
    """A line's labels' shared width (docs/spec.md SS3.1): its widest
    label's, measured as `fit` measures, so that the labels line up on a
    common edge -- the line's own center, or with ljust/rjust its left/
    right end."""
    fit: bool = False
    """Set by `_autosize_text()` (explicit `fit`, docs/spec.md SS3.3, or
    the implicit case -- no size given at all, ext): this shape's own
    `.w`/`.h` were computed to exactly hold `.texts` at the size a
    renderer will actually draw it, using real font metrics where
    available (`PilFontMetrics`). A renderer should therefore *not* also
    word-wrap this shape's text (ext): wrapping is for a *fixed*,
    author-chosen size that text may legitimately overflow, which this
    isn't -- and word-wrap masks a `fit` measurement that came out too
    small (the measuring font substitute isn't metrically identical to
    whatever the real theme font turns out to be) as silent, layout-
    changing reflow instead of a visible (and diagnosable) overflow."""
    text_dy: float = 0.0
    """How far (inches, y-up) this closed object's text block sits above
    its center, from its strings' above/below slots -- see
    `_text_placement()`. Text on one side clears the center by a small
    gap: a single `above` string sits just above it, `below` just below.
    Lines don't use this: their labels are placed per string instead
    (pptx_writer's `_line_label_rects()`)."""
    text_split: float = 0.0
    """Extra space (inches) before the first below-slotted string, when
    `above` and `below` strings are split around the center explicitly --
    see `_text_placement()`. The gap it opens is centered on the center."""
    behind: "Shape | None" = field(default=None, compare=False, repr=False)
    """The object this one was drawn `behind` (docs/spec.md SS3.1), whose
    overlap with it is meant (pikslide.pik.overlap)."""
    attach: bool = False
    """`attach` (issue #18): a line's ends attach to the objects they lie
    on, and it is written as a connector."""
    group: bool = False
    """`group` (issue #36): a block written as a PowerPoint group of its
    objects, so that they move together; otherwise its objects are
    written one by one (docs/spec.md SS3.1)."""
    aligned: bool = False
    """`aligned` (issue #54): a straight line's labels turned to its
    direction (label_angle())."""
    vertical: bool = False
    """`vertical` (issue #36): its text set vertically, as PowerPoint's
    East Asian vertical text (`eaVert`): each string a column, the first
    on the right; East Asian characters upright, others turned a quarter
    clockwise."""
    wrap: bool = False
    """`wrap` (issue #115): its text broken into lines where it reaches
    the object's width, which is meant; and, with no height given, the
    object as tall as they are (_wrap_height()). `fit` stays False, so
    that a renderer wraps the text."""
    anchor: str | None = None
    """`top` or `bottom` (issue #116): its text set at that end of its
    text area; None, in the middle."""
    connector_path: str = "straight"
    """`path NAME`: the form of an attached line's connector."""
    ends_named: tuple["Shape | None", "Shape | None"] = field(default=(None, None), compare=False, repr=False)
    """The objects a line's `from` and last `to` name, if any: what an
    attached line's start and end attach to."""
    attached: tuple[tuple["Shape", int] | None, tuple["Shape", int] | None] = field(
        default=(None, None), compare=False, repr=False)
    routed: bool = False
    """Whether an attached line with `path elbow` or `path curved` is
    written as that connector: its path is a route one can take, at right
    angles (_elbow_path()). A curved one is drawn through it (line_points())."""
    """An attached line's start and end: each the object it attached to,
    and which of its connection sites (connection_sites(), numbered as a
    connector numbers them), or None (_attach_lines())."""
    where: ast.Where | None = field(default=None, compare=False, repr=False)
    """Where its statement starts, for an error found after the layout
    (_attach_lines())."""

    def offset(self, edge: str | None) -> tuple[float, float]:
        return _edge_offset(self, edge)

    def edge_point(self, edge: str | None) -> tuple[float, float]:
        if edge == START:
            return self.enter
        if edge == END:
            return self.exit
        dx, dy = self.offset(edge)
        return (self.cx + dx, self.cy + dy)

    @property
    def bbox(self) -> tuple[float, float, float, float]:
        if self.path is not None and self.path:
            points = line_points(self)
            xs = [p[0] for p in points]
            ys = [p[1] for p in points]
            return (min(xs), min(ys), max(xs), max(ys))
        w2, h2 = self.w / 2, self.h / 2
        return (self.cx - w2, self.cy - h2, self.cx + w2, self.cy + h2)


@dataclass
class LayoutResult:
    shapes: list[Shape]
    """The top-level shapes, in source (z-)order. A "block" shape (docs/
    spec.md SS3.1, ext) is *not* flattened into this list -- its own
    children stay nested under its `.sublist`, recursively, mirroring the
    source's own nesting, even though a renderer flattens it right back
    out when drawing, unless it is a `group` (docs/spec.md SS3.1). Use
    `flatten_shapes()` for a flat view (bounding-box math, mainly)."""
    bbox: tuple[float, float, float, float]
    text_sizes: dict[str, float] = field(default_factory=dict)
    """The resolved `small`/`medium`/`large` text sizes (ext, inches), so a
    renderer draws text at the sizes this document actually used -- which
    may differ from the prelude's own 9/10.5/12pt if the program or a
    template's settings file (SS3.8) overrode them."""
    typeface: str = ""
    """The resolved `typeface` variable (docs/spec.md SS3.3, ext): empty
    means "the theme's own font" (a renderer should emit a symbolic
    `+mn-lt`/`+mj-lt` reference, not a literal name); non-empty is a literal
    family the program or a template's settings file (SS3.8) asked for
    explicitly, overriding the theme."""
    layout_name: str = ""
    """The resolved `layout` variable (docs/spec.md SS3.8, ext): empty
    means "the template's first layout with exactly one content
    placeholder" (a Title and Content layout); settable only by the
    prelude or a settings file, never a program (`_eval_assignment()`
    enforces this) -- used only when making a new slide from a
    `--template`."""
    warnings: list[LayoutWarning] = field(default_factory=list)
    """Problems with the diagram that didn't stop layout (e.g. text
    overflowing a fixed-size box). --strict leaves these alone."""
    stand_ins: list[str] = field(default_factory=list)
    """Warnings that the output uses a stand-in for what the deck will
    really have (e.g. a font that isn't installed, so `fit` measured with
    a substitute). --strict makes these errors (docs/spec.md SS5)."""


# ---------------------------------------------------------------------------
# Arcs: a quadratic Bezier curve, as pikchr draws one (issue #25)
# ---------------------------------------------------------------------------

ARC_SEGMENTS = 16
"""How many straight pieces stand in for an arc's curve wherever pikslide
judges a line by the points it passes through (its box, the overlap
warnings): as many as pikchr's arcCheck() samples it at."""


def arc_control_point(start: tuple[float, float], end: tuple[float, float], cw: bool) -> tuple[float, float]:
    """The control point of an arc's curve from `start` to `end`, as
    pikchr's arcControlPoint() puts it: half the chord off the chord's
    middle, on its left going clockwise (so that the curve turns right)
    and on its right going counterclockwise. A bare arc's control point
    is the corner it turns at, so the curve leaves heading one way and
    arrives heading the other."""
    mx, my = (start[0] + end[0]) / 2, (start[1] + end[1]) / 2
    dx, dy = end[0] - start[0], end[1] - start[1]
    if cw:
        return (mx - dy / 2, my + dx / 2)
    return (mx + dy / 2, my - dx / 2)


def curved_connector(route: list[tuple[float, float]]) -> list[tuple[tuple[float, float], ...]]:
    """The cubic Beziers (start, control, control, end) PowerPoint draws a
    curved connector with along an elbow `route` (curvedConnector2..5's
    geometry): through the middle of each segment but the first and last,
    each control a quarter of a segment from a bend, or half of the first
    or last; a straight route is the line itself."""
    if len(route) == 2:
        return [(route[0], route[0], route[1], route[1])]

    def at(i: int, f: float) -> tuple[float, float]:
        (x0, y0), (x1, y1) = route[i], route[i + 1]
        return (x0 + f * (x1 - x0), y0 + f * (y1 - y0))

    n = len(route) - 1
    if n == 2:
        return [(route[0], at(0, 0.5), at(1, 0.5), route[2])]
    curves = [(route[0], at(0, 0.5), at(1, 0.25), at(1, 0.5))]
    for i in range(1, n - 2):
        curves.append((at(i, 0.5), at(i, 0.75), at(i + 1, 0.25), at(i + 1, 0.5)))
    curves.append((at(n - 2, 0.5), at(n - 2, 0.75), at(n - 1, 0.5), route[n]))
    return curves


SPLINE_END_HANDLE = 5 / 24
"""How far towards the point before it the last control point of an open
spline is, as a fraction of the way there: PowerPoint's, though the first
is a sixth of the way to the point after the start (spline_curves())."""


def spline_curves(path: list[tuple[float, float]]) -> list[tuple[tuple[float, float], ...]]:
    """The cubic Beziers (start, control, control, end) a spline is drawn
    with through each point of its `path` (issue #41), as PowerPoint's
    Curve draws one, its points all Auto Points: each point's two control
    points on either side of it, along the line through the points before
    and after it, a sixth of their distance from it (a Catmull-Rom curve);
    at the start, a sixth of the way to the next point, and at the end
    SPLINE_END_HANDLE of the way to the one before. A closed path (its
    last point its first) goes on round its start as through any other
    point. Checked against the curves PowerPoint built through 15 paths
    (FreeformBuilder, msoEditingAuto) and read back (tests/fixtures/
    powerpoint_curves.txt), but for two pieces it writes straight, which
    this doesn't follow: one whose four points are all on one line, and
    the last of `right 1 then down 1`, though they aren't, which makes a
    corner there."""
    n = len(path) - 1
    closed = n > 2 and path[0] == path[-1]

    def handle(i: int, before: int, after: int, f: float) -> tuple[float, float]:
        (x0, y0), (x1, y1) = path[before], path[after]
        return (path[i][0] + f * (x1 - x0), path[i][1] + f * (y1 - y0))

    curves = []
    for i in range(n):
        if i > 0:
            c1 = handle(i, i - 1, i + 1, 1 / 6)
        elif closed:
            c1 = handle(0, n - 1, 1, 1 / 6)
        else:
            c1 = handle(0, 0, 1, 1 / 6)
        if i + 1 < n:
            c2 = handle(i + 1, i + 2, i, 1 / 6)
        elif closed:
            c2 = handle(n, 1, n - 1, 1 / 6)
        else:
            c2 = handle(n, n, n - 1, SPLINE_END_HANDLE)
        curves.append((path[i], c1, c2, path[i + 1]))
    return curves


def _bezier_points(curves: list[tuple[tuple[float, float], ...]]) -> list[tuple[float, float]]:
    """Cubic Beziers, each in ARC_SEGMENTS straight pieces."""
    points = [curves[0][0]]
    for p0, c1, c2, p1 in curves:
        for i in range(1, ARC_SEGMENTS + 1):
            t = i / ARC_SEGMENTS
            a, b, c, d = (1 - t) ** 3, 3 * t * (1 - t) ** 2, 3 * t * t * (1 - t), t ** 3
            points.append((a * p0[0] + b * c1[0] + c * c2[0] + d * p1[0], a * p0[1] + b * c1[1] + c * c2[1] + d * p1[1]))
    return points


def line_points(shape: Shape) -> list[tuple[float, float]]:
    """The points a line is drawn through: its path, or an arc's curve in
    ARC_SEGMENTS straight pieces, or a spline's or a curved connector's
    in as many to each of its Beziers (spline_curves(),
    curved_connector()). An arc's path is still its two ends, a spline's
    the points it is drawn through and a curved connector's the route it
    is drawn along, which is what `.start`/`.end` and --check give."""
    assert shape.path is not None
    if shape.routed and shape.connector_path == "curved":
        return _bezier_points(curved_connector(shape.path))
    if shape.kind == "spline" and len(shape.path) > 2:
        return _bezier_points(spline_curves(shape.path))
    if shape.kind != "arc" or len(shape.path) != 2:
        return shape.path
    (x0, y0), (x2, y2) = shape.path
    x1, y1 = arc_control_point(shape.path[0], shape.path[1], shape.cw)
    points = []
    for i in range(ARC_SEGMENTS + 1):
        t = i / ARC_SEGMENTS
        a, b, c = (1 - t) ** 2, 2 * t * (1 - t), t * t
        points.append((a * x0 + b * x1 + c * x2, a * y0 + b * y1 + c * y2))
    return points


# ---------------------------------------------------------------------------
# Edge/offset/chop geometry -- ported from box/ellipse/diamond Offset+Chop
# ---------------------------------------------------------------------------


def _box_offset(w: float, h: float, rad: float, edge: str) -> tuple[float, float]:
    w2, h2 = w / 2, h / 2
    rx = 0.0
    if rad > 0.0:
        rad = min(rad, w2, h2)
        rx = 0.29289321881345252392 * rad
    return {
        N: (0.0, h2), NE: (w2 - rx, h2 - rx), E: (w2, 0.0), SE: (w2 - rx, -(h2 - rx)),
        S: (0.0, -h2), SW: (-(w2 - rx), -(h2 - rx)), W: (-w2, 0.0), NW: (-(w2 - rx), h2 - rx),
    }.get(edge, (0.0, 0.0))


def _ellipse_offset(w: float, h: float, edge: str) -> tuple[float, float]:
    w2, h2 = w / 2, h / 2
    wd, hd = w2 * 0.70710678118654747608, h2 * 0.70710678118654747608
    return {
        N: (0.0, h2), NE: (wd, hd), E: (w2, 0.0), SE: (wd, -hd),
        S: (0.0, -h2), SW: (-wd, -hd), W: (-w2, 0.0), NW: (-wd, hd),
    }.get(edge, (0.0, 0.0))


def _diamond_offset(w: float, h: float, edge: str) -> tuple[float, float]:
    w2, w4, h2, h4 = w / 2, w / 4, h / 2, h / 4
    return {
        N: (0.0, h2), NE: (w4, h4), E: (w2, 0.0), SE: (w4, -h4),
        S: (0.0, -h2), SW: (-w4, -h4), W: (-w2, 0.0), NW: (-w4, h4),
    }.get(edge, (0.0, 0.0))


def _edge_offset(shape: Shape, edge: str | None) -> tuple[float, float]:
    if edge is None or edge == C:
        return (0.0, 0.0)
    if shape.kind in ELLIPSE_LIKE:
        return _ellipse_offset(shape.w, shape.h, edge)
    if shape.kind == "diamond":
        return _diamond_offset(shape.w, shape.h, edge)
    return _box_offset(shape.w, shape.h, shape.rad, edge)


def _octant_for(w: float, h: float, dx: float, dy: float) -> str:
    """Pick the compass point that a ray from the center towards (dx, dy)
    exits through, by an 8-way slope comparison."""
    if w <= 0 or h <= 0:
        return C
    sdx = dx * h / w
    if sdx > 0:
        if dy >= 2.414 * sdx:
            return N
        if dy >= 0.414 * sdx:
            return NE
        if dy >= -0.414 * sdx:
            return E
        if dy > -2.414 * sdx:
            return SE
        return S
    if dy >= -2.414 * sdx:
        return N
    if dy >= -0.414 * sdx:
        return NW
    if dy >= 0.414 * sdx:
        return W
    if dy > 2.414 * sdx:
        return SW
    return S


def _ellipse_chop(shape: Shape, from_pt: tuple[float, float]) -> tuple[float, float]:
    dx, dy = from_pt[0] - shape.cx, from_pt[1] - shape.cy
    if shape.w <= 0 or shape.h <= 0:
        return (shape.cx, shape.cy)
    s = shape.h / shape.w
    dq = dx * s
    dist = math.hypot(dq, dy)
    # Only a point inside the ellipse (dist, scaled to a circle of
    # diameter h, under its radius) has no boundary crossing to chop to.
    # Not `dist < h`: that also caught a point just outside -- e.g. a
    # neighbouring circle's near edge -- and ended the line at the center.
    if dist < shape.h / 2:
        return (shape.cx, shape.cy)
    return (shape.cx + 0.5 * dq * shape.h / (dist * s), shape.cy + 0.5 * dy * shape.h / dist)


def chop_point(shape: Shape, from_pt: tuple[float, float]) -> tuple[float, float]:
    """Where the segment from `from_pt` towards shape's center crosses its
    boundary."""
    if shape.kind in ELLIPSE_LIKE:
        return _ellipse_chop(shape, from_pt)
    dx, dy = from_pt[0] - shape.cx, from_pt[1] - shape.cy
    edge = _octant_for(shape.w, shape.h, dx, dy)
    ox, oy = shape.offset(edge)
    return (shape.cx + ox, shape.cy + oy)


def _translate(shape: Shape, dx: float, dy: float) -> None:
    shape.cx += dx
    shape.cy += dy
    shape.enter = (shape.enter[0] + dx, shape.enter[1] + dy)
    shape.exit = (shape.exit[0] + dx, shape.exit[1] + dy)
    if shape.path is not None:
        shape.path = [(x + dx, y + dy) for x, y in shape.path]
    for child in shape.sublist:
        _translate(child, dx, dy)


# ---------------------------------------------------------------------------
# Expression / position / place evaluation
# ---------------------------------------------------------------------------


def _find_by_text(pool: list[Shape], name: str) -> Shape | None:
    for shape in reversed(pool):
        if any(text == name for text, _flags in shape.texts):
            return shape
    return None


def _index_by_identity(pool: list[Shape], target: Shape) -> int:
    """`pool.index(target)`, but by identity (`is`), not `Shape`'s
    generated `==` -- see `_place()` in `_layout_statements()`."""
    for i, shape in enumerate(pool):
        if shape is target:
            return i
    raise LayoutError("internal error: behind-target not found in its own scope")


class _ApproxMetrics:
    """Default FontMetrics: the charwid/charht constants applied
    as a flat per-character/per-line estimate. Used whenever no real font
    metrics are supplied -- accurate enough for layout-only work, but a
    renderer that cares about matching its own font should supply its own
    FontMetrics to resolve_layout() instead (see pptx_writer.PilFontMetrics)."""

    def __init__(self, ctx: "_Ctx"):
        self._ctx = ctx

    def text_width(
        self, text: str, flags: list[str] = (), text_sizes: dict[str, float] | None = None, typeface: str = "",
        lang: str = "ja-JP",
    ) -> float:
        # Reads ctx.vars live, at call time -- always the object's own
        # (never stale, unlike PilFontMetrics below, so the explicit
        # `text_sizes` override this Protocol method accepts is unneeded
        # here and ignored, as are `typeface` and `lang`: every family is
        # charwid wide.
        charw = self._ctx.vars["charwid"] * _font_scale(flags, self._ctx)
        return charw * len(text)

    def line_height(self, flags: list[str] = (), text_sizes: dict[str, float] | None = None) -> float:
        return self._ctx.vars["charht"] * _font_scale(flags, self._ctx)


def _text_size_name(flags: list[str]) -> str:
    """Which of small/medium/large a text item's flags select (ext);
    pikslide's own three fixed sizes -- see docs/spec.md SS3.3. `big` is a synonym for `large`; the
    *last* size flag on the string wins."""
    name = "medium"
    for f in flags:
        if f in ("small", "medium", "large"):
            name = f
        elif f == "big":
            name = "large"
    return name


def _font_scale(flags: list[str], ctx: "_Ctx") -> float:
    """A text item's size, relative to `medium` (the default) -- the ratio
    the approximate metrics scale charht/charwid by. Reads
    `ctx.vars["small"/"medium"/"large"]` (ext), so a program's own override
    of those (`medium = 11pt`) is honoured, not just the prelude default."""
    medium = _as_number(ctx.vars.get("medium", 10.5 / 72.0), "a text size")
    if medium <= 0:
        return 1.0
    size = _as_number(ctx.vars.get(_text_size_name(flags), medium), "a text size")
    return size / medium


# ---------------------------------------------------------------------------
# The prelude (docs/spec.md SS3.7): read once, before every program.
# ---------------------------------------------------------------------------

_prelude_document_cache: ast.Document | None = None


def _prelude_document() -> ast.Document:
    """Parse `prelude.pik` (cached: the prelude is fixed at install time,
    packaged beside this module -- `uv build --wheel` checked to include it)."""
    global _prelude_document_cache
    if _prelude_document_cache is None:
        text = resources.files("pikslide").joinpath("prelude.pik").read_text(encoding="utf-8")
        _prelude_document_cache = parse(text, file="<prelude>")
    return _prelude_document_cache


def _eval_assignment(stmt: ast.AssignStatement, ctx: "_Ctx") -> None:
    """Evaluate one `name = expr`/`+=`/`-=`/`*=`/`/=` statement into
    `ctx.vars` -- shared by the prelude, a settings file, an included
    file, and a program's own top-level assignments, so all four follow
    the same rules (docs/spec.md SS2: "arithmetic on a color is an
    error"; fill/color are always coerced to a Color or None).

    `layout` (docs/spec.md SS3.8, ext) can be set only while loading the
    prelude or a settings file, never by a program (or anything a program
    brings in via `include`): "a .pik never chooses the deck's structure"."""
    if stmt.name == "layout" and not ctx._layout_assignment_allowed:
        raise LayoutError(
            "'layout' can only be set in a template's settings file, not in a "
            "program: a .pik never chooses the deck's structure"
        )
    current = ctx.vars.get(stmt.name, 0.0)
    rhs = eval_expr(stmt.value, ctx)
    if stmt.op == "=":
        result: PikValue = rhs
    else:
        if current is None or rhs is None or isinstance(current, (Color, str)) or isinstance(rhs, (Color, str)):
            raise LayoutError(f"'{stmt.name} {stmt.op}' requires a number, not a color or string")
        result = {
            "+=": current + rhs, "-=": current - rhs,
            "*=": current * rhs, "/=": current / rhs if rhs != 0 else current,
        }[stmt.op]
    if stmt.name == "fill":
        result = _as_color(result)
    elif stmt.name in _NOT_FILLS:
        result = _as_opaque(result, _NOT_FILLS[stmt.name])
    ctx.vars[stmt.name] = result


def _load_prelude(ctx: "_Ctx") -> None:
    """Run the prelude's own assignments into `ctx.vars`, in order. Its
    grammar is "definitions only" (docs/spec.md SS3.6/SS3.7: `define` and
    assignment); anything else appearing here would be a bug in
    `prelude.pik` itself, not user input, so it is asserted rather than
    reported as a normal diagnostic."""
    for stmt in _prelude_document().statements:
        assert isinstance(stmt, ast.AssignStatement), (
            f"prelude.pik: only assignments are allowed, found {type(stmt).__name__}"
        )
        _eval_assignment(stmt, ctx)


def _load_settings(ctx: "_Ctx", settings_text: str, settings_base_dir: str, settings_file: str) -> None:
    """Run a template's settings file's own assignments into `ctx.vars`,
    after the prelude and before the program (docs/spec.md SS3.8): the
    same "definitions only" format as an included file (SS3.6). This is a
    full, independent `parse()` of its own -- a settings file is never
    merged into the *program*'s own macro-expansion pass the way an
    `include` inside the program is, so there's no circular-import
    constraint here forcing a token-shape scan the way `include`'s
    `_validate_definitions_only()` needs; `define` and `include` both work
    inside it, resolved against `settings_base_dir` (its own directory).
    Its errors are in `settings_file`, its path, not the program."""
    doc = parse(settings_text, base_dir=settings_base_dir, file=settings_file)
    for stmt in doc.statements:
        if not isinstance(stmt, ast.AssignStatement):
            raise LayoutError(
                "a settings file must contain definitions only: "
                f"found a {type(stmt).__name__}", stmt.where
            )
        try:
            _eval_assignment(stmt, ctx)
        except LayoutError as e:
            _locate(e, stmt)
            raise


def default_text_sizes() -> dict[str, float]:
    """The prelude's own `small`/`medium`/`large` sizes, in inches -- for a
    renderer that needs a FontMetrics *before* calling `resolve_layout()`
    itself (docs/spec.md SS3.7; see `PilFontMetrics` in pptx_writer.py).
    Fixed to the prelude's own defaults: it does not reflect a later
    `medium = ...` override inside the document being rendered, since
    that override isn't known until layout is already under way."""
    ctx = _Ctx()
    return {name: _as_number(ctx.vars[name]) for name in ("small", "medium", "large")}


class _Ctx:
    def __init__(
        self,
        metrics: FontMetrics | None = None,
        image_metrics: ImageMetrics | None = None,
        base_dir: str = ".",
        settings_text: str | None = None,
        settings_base_dir: str = ".",
        template_defaults: dict[str, PikValue] | None = None,
        settings_file: str = "<settings>",
    ) -> None:
        self.vars: dict[str, PikValue] = {}
        self.scope_stack: list[dict[str, Shape]] = [{}]
        self.pool_stack: list[list[Shape]] = [[]]
        self.current: Shape | None = None
        self.metrics: FontMetrics = metrics if metrics is not None else _ApproxMetrics(self)
        self.image_metrics: ImageMetrics = image_metrics if image_metrics is not None else _PILImageMetrics()
        self.base_dir = base_dir
        self.warnings: list[LayoutWarning] = []
        # The names drawn objects have taken so far (_unique_name()).
        self.names: set[str] = set()
        # `layout` (docs/spec.md SS3.8) may be assigned while loading the
        # prelude or a settings file, below, but not once the actual
        # program starts (_eval_assignment() checks this).
        self._layout_assignment_allowed = True
        _load_prelude(self)
        # The template's own defaults (docs/spec.md SS3.8): over the
        # prelude's, under the settings file's.
        self.vars.update(template_defaults or {})
        if settings_text is not None:
            _load_settings(self, settings_text, settings_base_dir, settings_file)
        self._layout_assignment_allowed = False

    def lookup_name(self, path: list[str]) -> Shape | None:
        """A name resolves against the *current*
        scope only (no chaining out through enclosing blocks) -- first by
        an explicit "NAME: ..." label, then, if none matches, by exact text
        content on any object in that same scope."""
        head, rest = path[0], path[1:]
        shape = self.scope_stack[-1].get(head) or _find_by_text(self.pool_stack[-1], head)
        for part in rest:
            if shape is None:
                return None
            shape = shape.sublist_names.get(part) or _find_by_text(shape.sublist, part)
        return shape


_FUNCS = {
    "abs": abs,
    "cos": lambda x: math.cos(math.radians(x)),
    "sin": lambda x: math.sin(math.radians(x)),
    "sqrt": math.sqrt,
    "int": lambda x: float(int(x)),
    # The angle from (0, 0) to (x, y), in degrees as cos and sin take them.
    "atan2": lambda y, x: math.degrees(math.atan2(y, x)),
    "max": max,
    "min": min,
}

_PROP_GETTERS = {
    "width": lambda s: s.w, "height": lambda s: s.h, "radius": lambda s: s.rad,
    "diameter": lambda s: s.rad * 2, "thickness": lambda s: s.sw,
    "dashed": lambda s: s.dashed, "dotted": lambda s: s.dotted,
    "fill": lambda s: s.fill, "color": lambda s: s.text_color, "stroke": lambda s: s.color,
}


@_locating
def eval_expr(e: ast.Expr, ctx: _Ctx) -> PikValue | None:
    """Evaluate any value expression -- a number, a color, `None` (the
    `none`/`off` "no color" value), or a string (ext) -- to whatever it
    denotes. Arithmetic nodes (`BinOp` etc.) require numeric operands; see
    `_as_number()`. This also serves as `color-value`/`value` evaluation
    (docs/grammar.md): there is no separate rvalue-only evaluator."""
    if isinstance(e, ast.Num):
        return e.value
    if isinstance(e, ast.HexColor):
        return Color(rgb=e.rgb)
    if isinstance(e, ast.ThemeColor):
        return Color(theme_slot=_resolve_theme_slot(e.slot))
    if isinstance(e, ast.NoColor):
        return None
    if isinstance(e, ast.ColorMod):
        base = eval_expr(e.base, ctx)
        if not isinstance(base, Color):
            kind = "no color" if base is None else "a number" if isinstance(base, (int, float)) else "a string"
            raise LayoutError(f"'{e.op}' requires a color, not {kind}")
        amount = _as_number(eval_expr(e.amount, ctx), f"a {e.op} percentage") / 100.0
        if e.op == "transparent":
            if not 0.0 <= amount <= 1.0:
                raise LayoutError(f"'transparent {amount * 100:g}%': from 0% (opaque) to 100% (can't be seen)")
            return replace(base, transparency=amount)
        if e.op == "lighter":
            return replace(base, lum_mod=1.0 - amount, lum_off=amount)
        return replace(base, lum_mod=1.0 - amount, lum_off=0.0)  # 'darker'
    if isinstance(e, ast.StrLit):
        return e.value
    if isinstance(e, ast.Var):
        # An undefined variable is an error, not a silent 0.0. "did you mean accent1?" for a typo'd
        # `accent7` is docs/spec.md SS3.3's own example of this.
        if e.name not in ctx.vars:
            if e.name in RENAMED_VARIABLES:
                raise LayoutError(f"no such variable: {e.name}; it is {RENAMED_VARIABLES[e.name]} now")
            raise LayoutError(f"no such variable: {e.name}{_did_you_mean(e.name, ctx.vars.keys())}")
        return ctx.vars[e.name]
    if isinstance(e, ast.BinOp):
        left = _as_number(eval_expr(e.left, ctx))
        right = _as_number(eval_expr(e.right, ctx))
        if e.op == "+":
            return left + right
        if e.op == "-":
            return left - right
        if e.op == "*":
            return left * right
        return left / right if right != 0 else 0.0
    if isinstance(e, ast.UnaryOp):
        v = _as_number(eval_expr(e.operand, ctx))
        return -v if e.op == "-" else v
    if isinstance(e, ast.FuncCall):
        args = [_as_number(eval_expr(a, ctx)) for a in e.args]
        return float(_FUNCS[e.name](*args))
    if isinstance(e, ast.Dist):
        p1, p2 = eval_position(e.p1, ctx), eval_position(e.p2, ctx)
        return math.hypot(p2[0] - p1[0], p2[1] - p1[1])
    if isinstance(e, ast.PlaceCoord):
        pt = eval_place(e.place, ctx)
        return pt[0] if e.axis == "x" else pt[1]
    if isinstance(e, ast.ObjectProp):
        shape = resolve_object(e.obj, ctx)
        return _PROP_GETTERS.get(e.prop, lambda s: 0.0)(shape)
    raise LayoutError(f"cannot evaluate expression node: {type(e).__name__}")


RENAMED_VARIABLES = {"followed": "hlinkfollowed"}
"""The prelude's variables that have another name now, each with it:
`followed`, `hlink`'s pair, since `link` became an attribute (issue #91;
`link` itself the parser tells of)."""


def _did_you_mean(name: str, candidates) -> str:
    """"; did you mean X, Y, Z?" for the closest matches to `name` among
    `candidates`, or "" if nothing is close enough (docs/spec.md SS5:
    "unknown names ... are errors with suggestions, not silent
    fallbacks") -- shared so every "unknown name" error (an undefined
    variable, an image file) gives one the same way, not just
    `_resolve_preset_name()`, which is where this pattern started."""
    suggestions = difflib.get_close_matches(name, candidates, n=3)
    return f"; did you mean {', '.join(suggestions)}?" if suggestions else ""


def _resolve_theme_slot(slot: str) -> str:
    """Validate and canonicalize a `theme "slot"` name (docs/spec.md
    SS3.3): matched case-insensitively, an unknown name is an error that
    lists the ones this tool knows."""
    canonical = THEME_SLOTS.get(slot.lower())
    if canonical is None:
        known = ", ".join(sorted(THEME_SLOTS.values()))
        raise LayoutError(f"unknown theme slot {slot!r}; known slots are: {known}")
    return canonical


def _resolve_preset_name(name: str) -> str:
    """Validate and canonicalize a `shape preset-name` (docs/spec.md SS3.4):
    matched case-insensitively; an unknown name is an error that lists the
    nearest matches (too many presets, 177, to list them all)."""
    canonical = PRESET_NAMES.get(name.lower())
    if canonical is not None:
        return canonical
    raise LayoutError(f"unknown preset shape {name!r}{_did_you_mean(name, PRESET_NAMES.values())}")


# PNG/JPEG/GIF are handled entirely by Pillow and python-pptx's own
# add_picture(). SVG (docs/spec.md SS3.5, for icons that stay sharp at any
# size) is neither: Pillow can't read its dimensions (raises
# UnidentifiedImageError, checked) and add_picture() can't embed it
# (raises TypeError, checked) -- both need a real SVG renderer instead,
# see rasterize_svg() and pptx_writer.py's _add_image_shape().
_SUPPORTED_IMAGE_EXTENSIONS = {".png", ".jpg", ".jpeg", ".gif", ".svg"}


def _resolve_image_path(raw_path: str, base_dir: str) -> str:
    """Resolve an `image` object's path against `base_dir` (the source
    file's own directory, docs/spec.md SS3.5), and check it exists and is
    a format pikslide can read.

    Rejects an absolute path or one that escapes `base_dir`, the same
    containment `include` applies (docs/spec.md SS3.6) and for the same
    reason: a diagram may be written by an LLM, and must not be able to
    reach, or reveal the existence of, arbitrary local files."""
    if is_absolute(raw_path):
        raise LayoutError(f"image path must be relative, not {raw_path!r}")
    base = os.path.realpath(base_dir)
    resolved = os.path.realpath(os.path.join(base, raw_path))
    if not within(base, resolved):
        raise LayoutError(f"image path escapes its source directory: {raw_path!r}")
    if not os.path.isfile(resolved):
        try:
            siblings = os.listdir(os.path.dirname(resolved))
        except OSError:
            siblings = []
        raise LayoutError(f"image file not found: {raw_path!r}{_did_you_mean(os.path.basename(raw_path), siblings)}")
    ext = os.path.splitext(resolved)[1].lower()
    if ext not in _SUPPORTED_IMAGE_EXTENSIONS:
        raise LayoutError(f"unsupported image format {ext!r}: {raw_path!r}")
    return resolved


def _rsvg_convert_path() -> str:
    """The `rsvg-convert` (librsvg) executable SVG handling needs (docs/
    spec.md SS3.5), or a clear error naming it -- "without it, an .svg is
    an error that names the missing tool" -- rather than a confusing
    failure once it turns out to be missing partway through."""
    import shutil

    path = shutil.which("rsvg-convert")
    if path is None:
        raise LayoutError(
            "SVG images need rsvg-convert (from librsvg) on PATH, to produce the "
            "PNG fallback older PowerPoint versions show (docs/spec.md SS3.5); it was not found"
        )
    return path


@lru_cache(maxsize=128)
def rasterize_svg(svg_path: str) -> bytes:
    """PNG bytes for `svg_path`, via `rsvg-convert` (docs/spec.md SS3.5) --
    used both for `image`'s own aspect-ratio sizing (`_PILImageMetrics`,
    below: Pillow itself can't read an SVG's dimensions) and, by
    `pptx_writer.py`, for the actual embedded fallback bitmap -- the same
    icon is often placed more than once in one diagram, or sized (here)
    and then embedded (there) from the same file, so this is cached by
    path rather than re-running the external tool each time. Only a
    *successful* result is cached (`lru_cache` never caches a raised
    exception), so a missing-tool/bad-file error still surfaces on every
    call, not just the first."""
    import subprocess

    exe = _rsvg_convert_path()
    result = subprocess.run([exe, "--format=png", svg_path], capture_output=True, check=False)
    if result.returncode != 0:
        stderr = result.stderr.decode("utf-8", "replace").strip()
        raise LayoutError(f"rsvg-convert failed on {svg_path!r}: {stderr}")
    return result.stdout


@_locating
def eval_place(place: ast.Place, ctx: _Ctx) -> tuple[float, float]:
    if isinstance(place, ast.ObjectEdge):
        shape = resolve_object(place.obj, ctx)
        return shape.edge_point(place.edge)
    if isinstance(place, ast.NthVertex):
        shape = resolve_object(place.obj, ctx)
        pts = shape.path if shape.path else _rect_corners(shape)
        idx = (place.ordinal - 1) % len(pts)
        return pts[idx]
    raise LayoutError(f"cannot evaluate place node: {type(place).__name__}")


def _rect_corners(shape: Shape) -> list[tuple[float, float]]:
    x0, y0, x1, y1 = shape.bbox
    return [(x0, y0), (x1, y0), (x1, y1), (x0, y1)]


@_locating
def eval_position(pos: ast.Position, ctx: _Ctx) -> tuple[float, float]:
    if isinstance(pos, ast.Coord):
        return (_as_number(eval_expr(pos.x, ctx)), _as_number(eval_expr(pos.y, ctx)))
    if isinstance(pos, ast.PlacePosition):
        return eval_place(pos.place, ctx)
    if isinstance(pos, ast.OffsetPosition):
        bx, by = eval_place(pos.base, ctx)
        dx, dy = _as_number(eval_expr(pos.dx, ctx)), _as_number(eval_expr(pos.dy, ctx))
        return (bx + dx, by + dy) if pos.op == "+" else (bx - dx, by - dy)
    if isinstance(pos, ast.XYFromPositions):
        x, _ = eval_position(pos.x_from, ctx)
        _, y = eval_position(pos.y_from, ctx)
        return (x, y)
    if isinstance(pos, ast.Between):
        f = _as_number(eval_expr(pos.fraction, ctx))
        x1, y1 = eval_position(pos.p1, ctx)
        x2, y2 = eval_position(pos.p2, ctx)
        return (x1 + f * (x2 - x1), y1 + f * (y2 - y1))
    if isinstance(pos, ast.DirectionOffset):
        d = _as_number(eval_expr(pos.distance, ctx))
        bx, by = eval_position(pos.base, ctx)
        if pos.direction == "above":
            return (bx, by + d)
        if pos.direction == "below":
            return (bx, by - d)
        if pos.direction == "left of":
            return (bx - d, by)
        return (bx + d, by)  # "right of"
    if isinstance(pos, ast.HeadingOffset):
        d = _as_number(eval_expr(pos.distance, ctx))
        bx, by = eval_position(pos.base, ctx)
        angle = _HEADING_ANGLE.get(pos.edge, 0.0) if pos.edge is not None else _as_number(eval_expr(pos.angle, ctx))
        rad = math.radians(angle)
        return (bx + d * math.sin(rad), by + d * math.cos(rad))
    raise LayoutError(f"cannot evaluate position node: {type(pos).__name__}")


def _position_object_ref(pos: ast.Position, ctx: _Ctx) -> Shape | None:
    """If `pos` names an object directly (for chop purposes), return it."""
    if isinstance(pos, ast.PlacePosition) and isinstance(pos.place, ast.ObjectEdge):
        try:
            return resolve_object(pos.place.obj, ctx)
        except LayoutError:
            return None
    return None


def _named_object(pos: ast.Position, ctx: _Ctx) -> Shape | None:
    """The object a position is on or near, if it names one (`A`, `A.e`,
    `A.e + (0, 0.1)`, `0.1 below A.s`): what an attached line's end at it
    attaches to (issue #18)."""
    if isinstance(pos, (ast.DirectionOffset, ast.HeadingOffset)):
        return _named_object(pos.base, ctx)
    if isinstance(pos, ast.OffsetPosition):
        place = pos.base
    elif isinstance(pos, ast.PlacePosition):
        place = pos.place
    else:
        return None
    if not isinstance(place, ast.ObjectEdge):
        return None
    try:
        return resolve_object(place.obj, ctx)
    except LayoutError:
        return None


@_locating
def resolve_object(ref: ast.ObjectRef, ctx: _Ctx) -> Shape:
    if isinstance(ref, ast.ThisRef):
        if ctx.current is None:
            raise LayoutError("'this' used outside of an object definition")
        return ctx.current
    if isinstance(ref, ast.NameRef):
        shape = ctx.lookup_name(ref.path)
        if shape is None:
            raise LayoutError(f"undefined object: {'.'.join(ref.path)}")
        return shape
    if isinstance(ref, ast.NthRef):
        if ref.container is not None:
            container = resolve_object(ref.container, ctx)
            pool = container.sublist
        else:
            pool = ctx.pool_stack[-1]
        if ref.classname:
            pool = [s for s in pool if s.kind == ref.classname]
        if not pool:
            raise LayoutError("no matching object for an nth/last reference")
        idx = ref.ordinal - 1 if ref.ordinal > 0 else len(pool) + ref.ordinal
        if not 0 <= idx < len(pool):
            raise LayoutError("nth/last reference index out of range")
        return pool[idx]
    raise LayoutError(f"cannot resolve object reference: {type(ref).__name__}")


def _resolve_rel(rel: ast.RelExpr, default: float, ctx: _Ctx) -> float:
    if rel.abs is not None:
        return _as_number(eval_expr(rel.abs, ctx))
    if rel.percent is not None:
        return default * (_as_number(eval_expr(rel.percent, ctx)) / 100.0)
    return default


def _resolve_rel_current(rel: ast.RelExpr, current: float, ctx: _Ctx) -> float:
    if rel.abs is not None:
        return _as_number(eval_expr(rel.abs, ctx))
    if rel.percent is not None:
        return current * (_as_number(eval_expr(rel.percent, ctx)) / 100.0)
    return current


# ---------------------------------------------------------------------------
# Per-class default sizing (xInit)
# ---------------------------------------------------------------------------

# name -> (width-var, height-var) for the simple "look up two defaults" classes.
_SIMPLE_DEFAULTS = {
    "arrow": ("linewid", "lineht"),
    "line": ("linewid", "lineht"),
    "spline": ("linewid", "lineht"),
    "move": ("movewid", "lineht"),
    "box": ("boxwid", "boxht"),
    "cylinder": ("cylwid", "cylht"),
    "file": ("filewid", "fileht"),
    "ellipse": ("ellipsewid", "ellipseht"),
    "oval": ("ovalwid", "ovalht"),
    "diamond": ("diamondwid", "diamondht"),
}


def _var_number(ctx: "_Ctx", name: str) -> float:
    """A built-in default variable's value, as a number -- guards against
    e.g. `boxwid = red` leaving a Color where every size/geometry
    computation expects a float."""
    return _as_number(ctx.vars[name], f"a numeric value for {name!r}")


def _init_class_defaults(shape: Shape, classname: str, ctx: _Ctx) -> None:
    v = ctx.vars
    if classname in _SIMPLE_DEFAULTS:
        wname, hname = _SIMPLE_DEFAULTS[classname]
        shape.w, shape.h = _var_number(ctx, wname), _var_number(ctx, hname)
        if classname == "box":
            shape.rad = _var_number(ctx, "boxrad")
        elif classname == "oval":
            _round_oval(shape)
        elif classname == "cylinder":
            shape.rad = _var_number(ctx, "cylrad")
        elif classname == "file":
            shape.rad = _var_number(ctx, "filerad")
        if classname == "arrow":
            shape.rarrow = True
    elif classname == "circle":
        shape.w = shape.h = _var_number(ctx, "circlerad") * 2
        shape.rad = 0.5 * shape.w
    elif classname == "dot":
        shape.rad = _var_number(ctx, "dotrad")
        shape.w = shape.h = shape.rad * 2
        shape.fill = shape.color
    elif classname == "arc":
        shape.w = shape.h = _var_number(ctx, "arcrad")
    elif classname == "text":
        shape.w = shape.h = 0.0
    elif classname == "shape":
        shape.w, shape.h = _var_number(ctx, "boxwid"), _var_number(ctx, "boxht")
        shape.rad = _var_number(ctx, "boxrad")
    else:
        raise LayoutError(f"unknown object class: {classname}")


def _round_oval(shape: Shape) -> None:
    """An oval is a pill: a box whose ends are half circles, its corner
    radius half its shorter side (issue #52), as pikchr's is."""
    if shape.kind == "oval":
        shape.rad = 0.5 * min(shape.w, shape.h)


def _apply_circle_constraint(shape: Shape) -> None:
    if shape.kind != "circle":
        return
    d = max(shape.w, shape.h)
    shape.w = shape.h = d
    shape.rad = 0.5 * d


_TEXT_SIDE_GAP = 0.25  # extra clearance for one-sided above/below text, in medium line heights -- see _text_placement()


def _text_placement(shape: Shape, ctx: _Ctx) -> tuple[float, float]:
    """`(text_dy, text_split)` for `shape.texts`. text_dy is the vertical
    offset of the texts, drawn as one stacked block:
    half the height of the lines slotted above the center, less half of
    those slotted below (assign_text_slots()). Balanced text -- one
    un-flagged string, or `"a" "b"` split above/below -- gives 0.

    Text wholly on one side is moved a further `_TEXT_SIDE_GAP` line
    away, so its bottom (or top) doesn't touch a line drawn through the
    center -- about the clearance a line's own above/below label gets.
    Text split explicitly -- `"a" above "b" below`, above strings first --
    gets the same gap on each side as text_split, space opened between
    the two halves; the offset is unchanged, since that space is centered
    in the block. Un-flagged `"a" "b"` is an ordinary stacked block (two
    lines in a box) and gets no gap."""
    up = down = 0.0
    slots = assign_text_slots(shape.texts)
    for (_text, flags), slot in zip(shape.texts, slots):
        lh = ctx.metrics.line_height(flags, shape.text_sizes)
        if slot.startswith("above"):
            up += lh
        elif slot.startswith("below"):
            down += lh
    gap = _TEXT_SIDE_GAP * ctx.metrics.line_height([], shape.text_sizes)
    if all(s.startswith("above") for s in slots):
        return up / 2 + gap, 0.0
    if all(s.startswith("below") for s in slots):
        return -(down / 2 + gap), 0.0
    explicit = any("above" in flags or "below" in flags for _text, flags in shape.texts)
    sides = [s[:5] for s in slots]  # "above" / "below" / "cente"
    split = sides == sorted(sides, key=lambda side: side != "above") and "cente" not in sides
    return (up - down) / 2, (2 * gap if explicit and split else 0.0)


# How much bigger than its text (plus `margin` each side) `fit` makes a
# circle or an ellipse: the text box is the largest rectangle inscribed.
_TEXT_AREA_SCALE = {"circle": math.sqrt(2), "ellipse": math.sqrt(2)}

_MAX_WRAP_HEIGHT = 1000.0
"""How tall (inches) `wrap` makes an object before it takes its width to
leave its text no room."""

# The objects whose text wraps inside a fixed-size frame.
_FRAMED_TEXT_KINDS = {"box", "circle", "ellipse", "oval", "diamond", "cylinder", "file", "shape"}

# The preset each kind of object is drawn as; see preset_of().
_KIND_PRESETS = {
    "box": "rect", "circle": "ellipse", "ellipse": "ellipse", "oval": "roundRect", "dot": "ellipse",
    "diamond": "diamond", "cylinder": "can", "file": "foldedCorner", "text": "rect",
}


def preset_of(shape: Shape) -> str | None:
    """The preset geometry `shape` is drawn as: a `shape`'s own, a roundRect
    for a box with `rad` and for an oval, and for a text object the
    rectangle of its frame;
    None for what isn't drawn as a preset (a line, an image, a block)."""
    if shape.kind == "shape":
        return shape.preset
    if shape.kind == "box" and shape.rad > 0:
        return "roundRect"
    return _KIND_PRESETS.get(shape.kind)


def drawn_size(shape: Shape) -> tuple[float, float]:
    """`shape`'s own width and height: a turned one's unturned (`drawn`),
    any other's w and h."""
    return shape.drawn or (shape.w, shape.h)


def _text_area_rect(shape: Shape, w: float, h: float) -> tuple[float, float, float, float]:
    """Where PowerPoint sets `shape`'s text (left, top, right, bottom, in
    inches from its top left corner, unturned and unflipped), drawn `w` x
    `h`: its preset's text rectangle (text_area.text_rect()), less `margin`
    on each side and `vmargin` at the top and bottom. A diamond's rectangle
    is its middle half, a circle's its inscribed square, a parallelogram's
    leaves out the slanted ends."""
    preset = preset_of(shape)
    adjust = {}
    if preset == "roundRect" and shape.rad > 0 and min(w, h) > 0:
        # As pptx_writer sets it: the corner radius over the shorter side.
        adjust = {"adj": min(0.5, shape.rad / min(w, h)) * 100000}
    left, top, right, bottom = text_rect(preset, w, h, {**adjust, **shape.adjust})
    return (left + shape.text_margin, top + shape.text_vmargin,
            right - shape.text_margin, bottom - shape.text_vmargin)


def _text_area(shape: Shape, w: float, h: float) -> tuple[float, float]:
    """The width and height of `shape`'s text area (_text_area_rect())."""
    left, top, right, bottom = _text_area_rect(shape, w, h)
    return right - left, bottom - top


def anchored_top(shape: Shape, height: float) -> float:
    """The y (up) of the top of a text block `height` tall set at the end
    of `shape`'s text area its `anchor` names, before the shape is turned.
    Text taller than the area runs out of it at the other end."""
    w, h = drawn_size(shape)
    _left, top, _right, bottom = _text_area_rect(shape, w, h)
    at_top = shape.anchor == "top"
    if shape.flip_v:
        # The area is mirrored, and the text upside down in it.
        top, bottom, at_top = h - bottom, h - top, not at_top
    return shape.cy + h / 2 - (top if at_top else bottom - height)


def _text_area_width(shape: Shape) -> float:
    """The width of `shape`'s text area (_text_area())."""
    return _text_area(shape, *drawn_size(shape))[0]


def _text_area_height(shape: Shape) -> float:
    """The height of `shape`'s text area (_text_area())."""
    return _text_area(shape, *drawn_size(shape))[1]


def _broken_widths(metrics, shape: Shape, text: str, flags: list[str], width: float, first: float) -> list[float]:
    """How wide each line of `text`, a string of `shape`, is, broken into
    lines no wider than `width`, the first than `first`: its FontMetrics'
    `line_widths()`, or, for one with none, full lines and a last one of
    what is left."""
    measure = getattr(metrics, "line_widths", None)
    if measure is not None:
        return measure(text, flags, shape.text_sizes, shape.typeface, shape.lang, width, first)
    whole = metrics.text_width(text, flags, shape.text_sizes, shape.typeface, shape.lang)
    if whole <= first + 1e-9:
        return [whole]
    left = whole - first
    full = max(0, math.ceil(left / width - 1e-9) - 1)
    return [first] + [width] * full + [left - full * width]


def wrapped_widths(metrics, shape: Shape, width: float) -> list[list[float]] | None:
    """How wide each line of each of `shape`'s strings is, broken into
    lines in a text area `width` wide, a list's item in what its indent
    leaves (string_indents()); None where that leaves it no room."""
    indents = string_indents(metrics, shape)
    if any(width - max(indent.first, indent.rest) <= 0.0 for indent in indents):
        return None
    return [_broken_widths(metrics, shape, text, flags, width - indent.rest, width - indent.first)
            for (text, flags), indent in zip(shape.texts, indents)]


def _wrapped_height(shape: Shape, width: float, ctx: _Ctx) -> float:
    """How tall `shape`'s strings are, broken into lines in a text area
    `width` wide; infinitely, with no room in it."""
    lines = wrapped_widths(ctx.metrics, shape, width)
    if lines is None:
        return math.inf
    return sum(len(widths) * ctx.metrics.line_height(flags, shape.text_sizes)
               for widths, (_text, flags) in zip(lines, shape.texts))


# ---------------------------------------------------------------------------
# Lists: `bullet` and `number` on a string (issue #118)
# ---------------------------------------------------------------------------

# How far an item's text is from its mark's left, a bullet's and a
# number's, in its text's size: closer than PowerPoint's own buttons set
# it, 13.5 and 18 pt up to 12 pt text, which leaves too wide a gap at a
# diagram's sizes (issue #122). A number of two digits still fits.
_LIST_INDENT = {"bullet": 0.95, "number": 1.29}

_ROMAN = ((1000, "m"), (900, "cm"), (500, "d"), (400, "cd"), (100, "c"), (90, "xc"), (50, "l"), (40, "xl"),
          (10, "x"), (9, "ix"), (5, "v"), (4, "iv"), (1, "i"))


class StringIndent(NamedTuple):
    """Where one of an object's strings is set across its text area, in
    inches from the area's left: its mark, if one is drawn, the text of
    its first line, and that of the rest."""

    mark: str | None
    """The mark's text: a number's as it is counted, a bullet's kind."""
    left: float
    first: float
    rest: float


def list_indents(shape: Shape) -> list[tuple[float, float]]:
    """Where the mark and the text of each of `shape`'s strings go, in
    inches from the text area's left; both 0 for one with no mark. An
    item's mark is under the text of the item it is below, the last before
    it on a shallower level (issue #122): a bullet's indent further in for
    each level between them, or for each at all with no such item."""
    out: list[tuple[float, float]] = []
    above: list[tuple[int, float]] = []  # the items this one can be below: level, its text's left
    for (_text, flags), mark in itertools.zip_longest(shape.texts, shape.text_marks[:len(shape.texts)]):
        if mark is None:
            above = []
            out.append((0.0, 0.0))
            continue
        size = shape.text_sizes[_text_size_name(flags)]
        while above and above[-1][0] >= mark.level:
            above.pop()
        level, left = above[-1] if above else (0, 0.0)
        left += (mark.level - level - 1) * _LIST_INDENT["bullet"] * size
        text = left + _LIST_INDENT[mark.kind] * size
        above.append((mark.level, text))
        out.append((left, text))
    return out


def _number_text(style: str, n: int) -> str:
    """The `n`th number of a list as PowerPoint writes it (checked)."""
    if style == "paren":
        return f"{n})"
    if style == "circled":
        return chr(0x245F + n) if n <= 20 else str(n)
    if style == "alpha":
        return chr(ord("a") + (n - 1) % 26) * ((n - 1) // 26 + 1) + "."
    if style == "roman":
        out = ""
        for value, letters in _ROMAN:
            out += letters * (n // value)
            n %= value
        return out + "."
    return f"{n}."


def _count_item(shape: Shape, i: int) -> int:
    """Which number `shape.texts[i]`, a numbered one, has, as PowerPoint
    counts (checked): one more than the last with the same mark on its
    level. A string on a deeper level doesn't come between them; any
    other does, one with no mark being on the first level. One with no
    text has no number, and isn't counted."""
    mark = shape.text_marks[i]
    assert mark is not None
    n = 1
    for (text, _flags), before in zip(reversed(shape.texts[:i]), reversed(shape.text_marks[:i])):
        if before is not None and before.level > mark.level:
            continue
        if before != mark:
            break
        n += bool(text)
    return n


def string_indents(metrics, shape: Shape) -> list[StringIndent]:
    """Where each of `shape`'s strings is set across its text area: at its
    left, but a list's item, whose mark hangs before it. A mark too wide
    for that has the first line's text right after it (checked)."""
    out = []
    for i, ((text, flags), (left, rest)) in enumerate(zip(shape.texts, list_indents(shape))):
        mark = shape.text_marks[i] if i < len(shape.text_marks) else None
        if mark is None:
            out.append(StringIndent(None, 0.0, 0.0, 0.0))
            continue
        if not text:  # PowerPoint draws no mark on an empty paragraph
            out.append(StringIndent(None, left, rest, rest))
            continue
        if mark.kind == "bullet":
            out.append(StringIndent(mark.style, left, rest, rest))
            continue
        number = _number_text(mark.style, _count_item(shape, i))
        measure = getattr(metrics, "mark_width", None)
        width = (measure(mark, number, text, flags, shape.text_sizes, shape.typeface, shape.lang) if measure is not None
                 else metrics.text_width(number, flags, shape.text_sizes, shape.typeface, shape.lang))
        out.append(StringIndent(number, left, max(rest, left + width), rest))
    return out


def _widest(shape: Shape, ctx: _Ctx, at_least: int = 0) -> float:
    """How wide the widest of `shape`'s strings longer than `at_least`
    characters is on one line, with what it is indented by."""
    return max((indent.first + ctx.metrics.text_width(text, flags, shape.text_sizes, shape.typeface, shape.lang)
                for (text, flags), indent in zip(shape.texts, string_indents(ctx.metrics, shape))
                if len(text) > at_least), default=0.0)


def _check_list(shape: Shape, ctx: _Ctx) -> None:
    """What `bullet` and `number` can't go with."""
    mark = next((mark for mark in shape.text_marks if mark is not None), None)
    if mark is None:
        return
    if shape.kind not in _FRAMED_TEXT_KINDS and shape.kind != "text":
        raise LayoutError(f"'{mark.kind}' is only valid on a string of an object with text in it (a box, a shape, a "
                          f"text, ...), not of {_a(shape.kind)}")
    if shape.vertical:
        raise LayoutError(f"'{mark.kind}' doesn't apply to vertical text")
    if any(flag in ("above", "below") for _text, flags in shape.texts for flag in flags):
        raise LayoutError(f"'above' and 'below' don't go with '{mark.kind}' on one object")


def _column_length(metrics, text: str, flags: list[str], sizes: dict[str, float] | None, typeface: str,
                   lang: str) -> float:
    """How long `text` is set vertically (`vertical`): its FontMetrics'
    `column_length()`, or, for one with none, as long as it is wide."""
    length = getattr(metrics, "column_length", None) or metrics.text_width
    return length(text, flags, sizes, typeface, lang)


def _check_list_alignment(shape: Shape, label: str | None, ctx: _Ctx) -> None:
    """Warn about a list with no `ljust`: each item is then set by its own
    length, and their marks don't line up."""
    mark = next((mark for mark in shape.text_marks if mark is not None), None)
    if mark is None or shape.just == "ljust":
        return
    what = label if label is not None else f'{shape.kind} "{shape.texts[0][0]}"'
    side = "right-aligned" if shape.just == "rjust" else "centered"
    ctx.warnings.append(LayoutWarning(
        f"{what}: a list's items are {side}, so their {mark.kind}s don't line up; add ljust"
        + (", not rjust" if shape.just else ""), (shape.name,) if shape.name else ()))


def _check_text_overflow(shape: Shape, label: str | None, ctx: _Ctx) -> None:
    """Warn when a fixed-size object's widest string is wider than its text
    area -- its preset's text rectangle less `margin` on each side (issues
    #8, #12). A renderer word-wraps such text (Shape.fit), which would
    otherwise go unnoticed. A one-character string can't wrap, so it never
    counts. With `wrap` it's meant, and what is told is lines taller than
    the text area (issue #115)."""
    if shape.wrap and shape.texts:
        width, usable = _text_area(shape, *drawn_size(shape))
        tall = _wrapped_height(shape, width, ctx)
        if tall > usable + 1e-6:
            what = label if label is not None else f'{shape.kind} "{shape.texts[0][0]}"'
            size = (f"wrapped text overflows the usable height ({tall:.2f} in > {max(usable, 0.0):.2f} in)"
                    if tall < math.inf else "its width leaves its text no room to wrap in")
            advice = ("make it bigger" if shape.kind == "circle"
                      else "heighten or widen it, or leave its height out")
            ctx.warnings.append(LayoutWarning(f"{what}: {size}; {advice}", (shape.name,) if shape.name else ()))
        return
    if shape.fit or shape.kind not in _FRAMED_TEXT_KINDS:
        return
    if shape.vertical:
        longest = max(
            (_column_length(ctx.metrics, text, flags, shape.text_sizes, shape.typeface, shape.lang)
             for text, flags in shape.texts if len(text) > 1),
            default=0.0,
        )
        usable = _text_area_height(shape)
        if longest > usable + 1e-6:
            what = label if label is not None else f'{shape.kind} "{shape.texts[0][0]}"'
            ctx.warnings.append(LayoutWarning(
                f"{what}: vertical text overflows the usable height ({longest:.2f} in > {usable:.2f} in) and "
                "will wrap; heighten it, reduce vmargin, or use fit",
                (shape.name,) if shape.name else (),
            ))
        return
    widest = _widest(shape, ctx, at_least=1)
    if widest == 0.0:
        return
    usable = _text_area_width(shape)
    if widest > usable + 1e-6:
        what = label if label is not None else f'{shape.kind} "{shape.texts[0][0]}"'
        ctx.warnings.append(LayoutWarning(
            f"{what}: text overflows the usable width ({widest:.2f} in > {usable:.2f} in) and will wrap; "
            "widen it, reduce margin, use fit, or, if it's meant to, wrap",
            (shape.name,) if shape.name else (),
        ))


# Presets whose box has no outline: with no fill, only their lines show,
# and the outlined preset to use instead.
_UNOUTLINED_CALLOUTS = {
    "callout1": "borderCallout1", "callout2": "borderCallout2", "callout3": "borderCallout3",
    "accentCallout1": "accentBorderCallout1", "accentCallout2": "accentBorderCallout2",
    "accentCallout3": "accentBorderCallout3",
}


def _check_unoutlined(shape: Shape, ctx: _Ctx) -> None:
    """Warn about a callout whose box doesn't show: one with no outline,
    and no fill. Drawn `invis`, nothing of it is meant to show but its
    text."""
    preset = shape.preset or ""
    outlined = _UNOUTLINED_CALLOUTS.get(preset)
    if outlined is None or shape.fill is not None or shape.sw < 0:
        return
    lines = "accent bar and leader line show" if preset.startswith("accent") else "leader line shows"
    ctx.warnings.append(LayoutWarning(
        f"{shape.name}: {preset}'s box has no outline, so with no fill only its {lines}; "
        f"give it a fill, or use {outlined}",
        (shape.name,) if shape.name else (),
    ))


# ---------------------------------------------------------------------------
# Preset handles (issue #20): `adjust NAME VALUE` and `tip at P`
# ---------------------------------------------------------------------------


@dataclass(frozen=True)
class _Handle:
    """A handle pikslide gives a name to: a length, which sets one of the
    preset's adjust values."""

    guide: str
    along: str
    """"w" or "h": the side the length runs along, which a % is of."""
    per: str
    """"w", "h" or "ss" (the shorter side): what OOXML measures the adjust
    value in, 100000 for 1."""
    limit: float = 1.0
    """The longest it can be, as a fraction of `along`; PowerPoint draws a
    longer one at that."""


def _block_arrow(across: str, along: str, limit: float = 1.0) -> dict[str, _Handle]:
    return {"shaft.width": _Handle("adj1", across, across), "head.length": _Handle("adj2", along, "ss", limit)}


_HANDLES: dict[str, dict[str, _Handle]] = {
    "rightArrow": _block_arrow("h", "w"),
    "leftArrow": _block_arrow("h", "w"),
    "notchedRightArrow": _block_arrow("h", "w"),
    "stripedRightArrow": _block_arrow("h", "w", 0.84375),
    "leftRightArrow": _block_arrow("h", "w", 0.5),
    "upArrow": _block_arrow("w", "h"),
    "downArrow": _block_arrow("w", "h"),
    "upDownArrow": _block_arrow("w", "h", 0.5),
    "homePlate": {"head.length": _Handle("adj", "w", "ss")},
    "chevron": {"head.length": _Handle("adj", "w", "ss")},
}
"""The handles pikslide names, by preset; any preset's adjust values can
also be set by their own names."""

_WEDGE_CALLOUTS = {"wedgeRectCallout", "wedgeRoundRectCallout", "wedgeEllipseCallout", "cloudCallout"}
"""Callouts with a tip, at adj1, adj2 from their center."""

_LINE_CALLOUTS = {f"{family}{n}": n + 1 for family in ("callout", "borderCallout", "accentCallout",
                                                       "accentBorderCallout") for n in (1, 2, 3)}
"""Callouts with a leader line, and its number of points: each an
(adj y, adj x) pair from the box's top left corner, the last its tip."""

TIP_CALLOUTS: dict[str, int] = {**dict.fromkeys(sorted(_WEDGE_CALLOUTS), 0), **_LINE_CALLOUTS}
"""The callouts `tip at` points: 0 for one with a tip, else the number of
points of its leader line."""

_HANDLE_DOCS = {"shaft.width": "the shaft's width", "head.length": "the head's length"}

_LEADER_GAP = 1 / 12
"""How far the leader line starts off the box, and each bend further, as
the presets draw them by default: a fraction of the box's side."""


def _handle_names(preset: str) -> list[str]:
    """The names a preset's handles go by (`adjust NAME`): the ones
    pikslide gives, then the preset's own adjust values."""
    return [*_HANDLES.get(preset, {}), *(name for name, _value in ADJUST_VALUES.get(preset, ()))]


def shape_handles(preset: str) -> dict[str, tuple[str, str]]:
    """The handles pikslide names on a preset: what each sets, and the
    side ("width" or "height") a % of it is of."""
    return {name: (_HANDLE_DOCS[name], "width" if handle.along == "w" else "height")
            for name, handle in _HANDLES.get(preset, {}).items()}


def _handled_preset(shape: Shape, word: str) -> str:
    if shape.kind != "shape" or shape.preset is None:
        raise LayoutError(f"'{word}' is only valid on a preset shape (shape NAME)")
    return shape.preset


def _apply_adjust(shape: Shape, attr: ast.Adjust, ctx: _Ctx) -> None:
    preset = _handled_preset(shape, "adjust")
    if attr.name in _HANDLES.get(preset, {}):
        percent = attr.value.percent is not None
        value = _as_number(eval_expr(attr.value.percent if percent else attr.value.abs, ctx))
        if value < 0:
            raise LayoutError(f"adjust {attr.name} can't be negative")
        shape.handles[attr.name] = (value / 100 if percent else value, percent)
    elif any(name == attr.name for name, _value in ADJUST_VALUES[preset]):
        if attr.value.percent is not None:
            raise LayoutError(f"adjust {attr.name} takes the value OOXML writes, 100000 for 1, not a %")
        shape.adjust[attr.name] = _as_number(eval_expr(attr.value.abs, ctx))
    elif not _handle_names(preset):
        raise LayoutError(f"{preset} has no handles to adjust")
    else:
        names = _handle_names(preset)
        raise LayoutError(f"{preset} has no handle {attr.name}: it has {', '.join(names)}"
                          f"{_did_you_mean(attr.name, names)}")


def _handle_lengths(shape: Shape, w: float, h: float) -> Iterator[tuple[str, _Handle, float, float]]:
    """Each of `shape`'s named handles drawn `w` x `h`: its name, what it
    is, its length, and the length of the side it runs along."""
    for name, (value, percent) in shape.handles.items():
        handle = _HANDLES[shape.preset or ""][name]
        along = w if handle.along == "w" else h
        yield name, handle, value * along if percent else value, along


def _handle_values(shape: Shape, w: float, h: float) -> dict[str, float]:
    """The adjust values `shape`'s named handles set, drawn `w` x `h`."""
    out = {}
    for _name, handle, length, _along in _handle_lengths(shape, w, h):
        per = {"w": w, "h": h, "ss": min(w, h)}[handle.per]
        out[handle.guide] = length / per * 100000 if per > 0 else 0.0
    return out


def _fit_preset(shape: Shape, preset: str, text_w: float, text_h: float) -> tuple[float, float]:
    """fit_size() at `shape`'s adjust values. A handle's length, unlike an
    adjust value, doesn't grow with the shape: size it again at the
    values that length gives, until the size settles."""
    w, h = fit_size(preset, text_w, text_h, shape.adjust)
    for _ in range(20) if shape.handles else ():
        nw, nh = fit_size(preset, text_w, text_h, {**shape.adjust, **_handle_values(shape, w, h)})
        if abs(nw - w) < 1e-6 and abs(nh - h) < 1e-6:
            break
        w, h = nw, nh
    return w, h


def _resolve_handles(shape: Shape, ctx: _Ctx) -> None:
    """Turn a laid-out shape's named handles and tip into adjust values,
    warning about a handle longer than the preset draws it. Relative to
    the shape, they stay right when a block moves it."""
    w, h = drawn_size(shape)
    if shape.handles:
        for name, handle, length, along in _handle_lengths(shape, w, h):
            if length > handle.limit * along + 1e-6:
                ctx.warnings.append(LayoutWarning(
                    f"{shape.name}: {name} {length:.2f} in is longer than {shape.preset} can draw it "
                    f"({handle.limit * along:.2f} in, so it is drawn at that); make it shorter, or the shape bigger",
                    (shape.name,) if shape.name else (),
                ))
        shape.adjust.update(_handle_values(shape, w, h))
    if shape.tip is not None:
        shape.adjust.update(_tip_values(shape, shape.tip))


def _tip_values(shape: Shape, tip: tuple[float, float]) -> dict[str, float]:
    """The adjust values that point a callout at `tip`, a turned one too
    (turn())."""
    [tip] = turn(shape, [tip], back=True)
    preset = shape.preset or ""
    w, h = (max(side, 1e-9) for side in drawn_size(shape))
    if preset in _WEDGE_CALLOUTS:
        return {"adj1": (tip[0] - shape.cx) / w * 100000, "adj2": (shape.cy - tip[1]) / h * 100000}
    # A leader line: from the side facing the tip, at the point nearest
    # it, out a gap and, with bends, a gap further; with two, along that
    # side as far as the tip, then to it. An accent bar is upright, at the
    # line's start, so an accent callout's line leaves a left or right side.
    # Fractions of the box, from its top left corner, y down.
    x = (tip[0] - (shape.cx - w / 2)) / w
    y = ((shape.cy + h / 2) - tip[1]) / h
    beyond_x = max(-x, x - 1, 0.0) * w
    beyond_y = max(-y, y - 1, 0.0) * h
    gap = _LEADER_GAP
    if beyond_x >= beyond_y or preset.startswith("accent"):
        out = -1 if x < 0.5 else 1
        side = 0.0 if out < 0 else 1.0
        along = min(max(y, 0.0), 1.0)
        points = [(side + out * gap, along), (side + 2 * out * gap, along), (side + 2 * out * gap, y)]
    else:
        out = -1 if y < 0.5 else 1
        side = 0.0 if out < 0 else 1.0
        along = min(max(x, 0.0), 1.0)
        points = [(along, side + out * gap), (along, side + 2 * out * gap), (x, side + 2 * out * gap)]
    n = _LINE_CALLOUTS[preset]
    values = {}
    for k, (px, py) in enumerate([*points[:n - 1], (x, y)]):
        values[f"adj{2 * k + 1}"] = py * 100000
        values[f"adj{2 * k + 2}"] = px * 100000
    return values


def callout_points(shape: Shape) -> list[tuple[float, float]]:
    """Where a callout's tip, or the points of its leader line, are drawn
    (inches, y up), the tip last, from its adjust values or else the
    preset's defaults: often outside its box, which its bbox is (issue
    #30). Empty for any other shape."""
    preset = shape.preset or ""
    if preset not in TIP_CALLOUTS:
        return []
    values = {**dict(ADJUST_VALUES[preset]), **shape.adjust}
    w, h = drawn_size(shape)
    if preset in _WEDGE_CALLOUTS:
        return turn(shape, [(shape.cx + values["adj1"] / 100000 * w, shape.cy - values["adj2"] / 100000 * h)])
    left, top = shape.cx - w / 2, shape.cy + h / 2
    return turn(shape, [
        (left + values[f"adj{2 * k + 2}"] / 100000 * w, top - values[f"adj{2 * k + 1}"] / 100000 * h)
        for k in range(TIP_CALLOUTS[preset])
    ])


# The lines `aligned` turns the labels of: those of one straight segment.
_ALIGNED_KINDS = {"line", "arrow", "move"}


def label_angle(shape: Shape) -> float:
    """The angle an `aligned` line's labels are turned to (issue #54), in
    degrees counterclockwise: the line's direction from its start to its
    end, never upside down (-90 < angle <= 90). 0 for any other shape."""
    if not shape.aligned or not shape.path or len(shape.path) < 2:
        return 0.0
    (x0, y0), (x1, y1) = shape.path[0], shape.path[-1]
    if (x0, y0) == (x1, y1):
        return 0.0
    angle = math.degrees(math.atan2(y1 - y0, x1 - x0))
    if angle > 90:
        angle -= 180
    elif angle <= -90:
        angle += 180
    return angle


def turn_about(center: tuple[float, float], degrees: float,
               points: list[tuple[float, float]]) -> list[tuple[float, float]]:
    """`points` turned counterclockwise by `degrees` about `center`."""
    if not degrees:
        return points
    angle = math.radians(degrees)
    cos, sin = math.cos(angle), math.sin(angle)
    cx, cy = center
    return [(cx + (x - cx) * cos - (y - cy) * sin, cy + (x - cx) * sin + (y - cy) * cos) for x, y in points]


def turn(shape: Shape, points: list[tuple[float, float]], back: bool = False) -> list[tuple[float, float]]:
    """Where `points`, in the box of a preset shape turned or flipped
    (issue #26), are drawn: mirrored in the box, then turned clockwise
    about its center, as PowerPoint draws it (checked). `back`, the other
    way: where in the box a point drawn there is."""
    if not (shape.rotate or shape.flip_h or shape.flip_v):
        return points
    angle = math.radians(shape.rotate)
    cos, sin = math.cos(angle), math.sin(angle)
    fx, fy = (-1 if shape.flip_h else 1), (-1 if shape.flip_v else 1)
    out = []
    for x, y in points:
        dx, dy = x - shape.cx, y - shape.cy
        if back:
            dx, dy = dx * cos - dy * sin, dx * sin + dy * cos
            dx, dy = dx * fx, dy * fy
        else:
            dx, dy = dx * fx, dy * fy
            dx, dy = dx * cos + dy * sin, dy * cos - dx * sin
        out.append((shape.cx + dx, shape.cy + dy))
    return out


def _autosize_text(shape: Shape, ctx: _Ctx) -> None:
    """Size a "fit" object to its text using ctx.metrics: the pptx
    backend's PilFontMetrics measures actual glyph widths; only the fallback _ApproxMetrics estimates from flat constants.

    Measures at `shape.text_sizes` (docs/spec.md SS3.3, ext) -- captured
    when this object was created, in `_layout_object()` -- not whatever
    text_sizes a renderer's FontMetrics might otherwise default to, so a
    `medium`/etc. override elsewhere in the document can't retroactively
    change how an earlier "fit" object was measured."""
    if not shape.texts:
        return
    m = ctx.metrics
    sizes = shape.text_sizes
    if shape.vertical:
        # Columns side by side, each a line high (wide), as long as its text.
        longest = max(
            (_column_length(m, text, flags, sizes, shape.typeface, shape.lang) for text, flags in shape.texts),
            default=0.0,
        )
        shape.w = sum(m.line_height(flags, sizes) for _text, flags in shape.texts) + 2 * shape.text_margin
        shape.h = longest + 2 * shape.text_vmargin
    else:
        shape.w = _widest(shape, ctx) + 2 * shape.text_margin
        shape.h = sum(m.line_height(flags, sizes) for _text, flags in shape.texts) + 2 * shape.text_vmargin
    # The object stays centered on its own position with the text shifted
    # off that center, so it grows by the shift on both sides (as pikchr's
    # own size-to-fit does), keeping .n/.s clear of the text.
    dy, split = _text_placement(shape, ctx)
    shape.h += 2 * abs(dy) + split
    scale = _TEXT_AREA_SCALE.get(shape.kind, 1.0)
    if shape.kind in ("shape", "diamond"):
        # A preset's text is set in its text rectangle, which for many is
        # smaller than the shape: a parallelogram's leaves out the slanted
        # ends, a diamond's is its middle half. Size the shape for that
        # rectangle to hold the text, so that one of the same size made
        # without `fit` (`same as`, `width A.wid`) holds it too.
        preset = preset_of(shape)
        assert preset is not None
        shape.w, shape.h = _fit_preset(shape, preset, shape.w, shape.h)
    elif shape.kind == "oval":
        # A pill: a roundRect, its corners half its shorter side, whose
        # text rectangle is inset by about 0.3 of that at each side.
        shape.w, shape.h = fit_size("roundRect", shape.w, shape.h, {"adj": 50000})
    elif shape.kind in ("circle", "ellipse"):
        # The largest axis-aligned rectangle inscribed in an ellipse of
        # full width/height (W, H) is (W/sqrt(2)) x (H/sqrt(2)) -- so to
        # give the text box that exact size, the ellipse's own bounding
        # box (what shape.w/.h become) must be sqrt(2) times bigger in
        # each dimension.
        shape.w *= scale
        shape.h *= scale
    elif shape.kind == "cylinder":
        # A cylinder's top end is drawn as an ellipse dipping into the
        # shape from the top, so the usable (rectangular) text area is
        # shorter than the full bounding height -- checked empirically
        # (rendered, at a few heights): the fit-computed height needs
        # about this much more before text clears the end's curve. Only
        # height is affected -- the end doesn't narrow the usable width.
        shape.h *= 1.5
    _apply_circle_constraint(shape)
    shape.fit = True


def _check_wrap(shape: Shape, build: "_Build") -> None:
    """What `wrap` (issue #115) can't go with."""
    if build.fit:
        raise LayoutError("both 'wrap' and 'fit' on one object: 'wrap' breaks the text at the object's width, "
                          "'fit' makes the object as wide as the text; leave one out")
    if shape.vertical:
        raise LayoutError("'wrap' doesn't apply to vertical text")
    if any(flag in ("above", "below") for _text, flags in shape.texts for flag in flags):
        raise LayoutError("'above' and 'below' don't apply to wrapped text")
    if shape.w <= 0.0:
        raise LayoutError(f"'wrap' on {_a(shape.kind)} with no width to break its text at: give it one, "
                          f"such as 'width 2'")


def _wrap_height(shape: Shape, ctx: _Ctx) -> None:
    """Make a `wrap` object just as tall as its text area needs to be to
    hold its strings, broken into lines at the area's width (issue #115).
    How wide and tall the area is can both depend on the shape's height
    (an arrow's head is as long as its shorter side), so try heights, each
    a little taller, until one holds the text, then close in on the least."""
    heights: dict[float, float] = {}

    def holds(h: float) -> bool:
        if shape.kind == "oval":
            shape.rad = 0.5 * min(shape.w, h)  # as _round_oval() will set it
        if shape.handles:
            shape.adjust.update(_handle_values(shape, shape.w, h))
        width, height = _text_area(shape, shape.w, h)
        if width <= 0.0 or height <= 0.0:
            return False
        if width not in heights:
            heights[width] = _wrapped_height(shape, width, ctx)
        return heights[width] <= height + 1e-9

    adjust = dict(shape.adjust)
    low, high = 0.0, ctx.metrics.line_height([], shape.text_sizes)
    while not holds(high):
        low, high = high, high * 1.25
        if high > _MAX_WRAP_HEIGHT:
            raise LayoutError(f"{_a(shape.kind)} {shape.w:.2f} in wide leaves its text no room to wrap in: "
                              "widen it, or reduce margin")
    for _ in range(40):
        middle = (low + high) / 2
        if holds(middle):
            high = middle
        else:
            low = middle
    shape.adjust = adjust
    shape.h = high


def _size_image(shape: Shape, ctx: _Ctx) -> None:
    """Apply docs/spec.md SS3.5's sizing rule: both `width` and `height`
    given -> stretched (already done by plain NumProperty application, and
    needs no image read at all); one given -> the other follows the aspect
    ratio; neither given -> fit inside boxwid x boxht, aspect preserved."""
    if shape.w > 0.0 and shape.h > 0.0:
        return
    assert shape.image_path is not None
    nat_w, nat_h = ctx.image_metrics.size(shape.image_path)
    if nat_w <= 0.0 or nat_h <= 0.0:
        raise LayoutError(f"image has no size: {shape.image_path}")
    aspect = nat_w / nat_h
    if shape.w > 0.0:
        shape.h = shape.w / aspect
    elif shape.h > 0.0:
        shape.w = shape.h * aspect
    else:
        box_w, box_h = _var_number(ctx, "boxwid"), _var_number(ctx, "boxht")
        if aspect > box_w / box_h:
            shape.w, shape.h = box_w, box_w / aspect
        else:
            shape.w, shape.h = box_h * aspect, box_h


# ---------------------------------------------------------------------------
# Attribute application
# ---------------------------------------------------------------------------


@dataclass
class _Build:
    direction: int
    at: tuple[float, float] | None = None
    with_edge: str | None = None
    with_pos: tuple[float, float] | None = None
    path: list[tuple[float, float]] = field(default_factory=list)
    seg_objs: list[Shape | None] = field(default_factory=list)  # parallel to path[1:]
    seg_named: list[Shape | None] = field(default_factory=list)  # parallel to path[1:]: see _named_object()
    from_named: Shape | None = None
    connector_path: str | None = None
    from_obj: Shape | None = None
    chop: bool = False
    fill: ast.ColorProperty | None = None
    """A line's `fill`, as written: an error unless the line is closed (issue #53)."""
    fit: bool = False
    height_given: bool = False
    """Whether a height was written, or copied by `same`: `wrap` keeps it."""
    then_flag: bool = False
    behind: Shape | None = None
    """The object `behind X` names (docs/spec.md SS3.1, ext), resolved here
    during attribute application (where `ast.Behind`'s target is a plain
    `ast.ObjectRef`, same as `same as X`); `_layout_statements()` reorders
    the finished shape to sit immediately before it once `_layout_object()`
    returns, since it isn't in any pool yet at attribute-application time."""
    mtpath: int = 0  # bitmask on the *current* point: 1 = x already set, 2 = y already set
    link: ast.Link | None = None
    """The object's `link`, as written: an error on a text with no strings
    (issue #91), which only the whole attribute list tells."""


def _start_point(shape: Shape, build: "_Build") -> tuple[float, float]:
    return build.at if build.at is not None else (shape.cx, shape.cy)


def _ensure_start(build: "_Build", shape: Shape) -> None:
    if not build.path:
        build.path.append(_start_point(shape, build))


def _new_point(build: "_Build") -> None:
    """Start a new path point as a copy of the
    current last one (so a lone axis-move from it becomes a diagonal)."""
    build.path.append(build.path[-1])
    build.seg_objs.append(None)
    build.seg_named.append(None)
    build.mtpath = 0


def _append_segment(build: "_Build", shape: Shape, pt: tuple[float, float], obj: Shape | None,
                    named: Shape | None = None) -> None:
    """Always-new-point movement, for absolute moves ('to', heading)."""
    _ensure_start(build, shape)
    if len(build.path) == 1 or build.mtpath == 3 or build.then_flag:
        _new_point(build)
    build.path[-1] = pt
    build.seg_objs[-1] = obj
    build.seg_named[-1] = named
    build.mtpath = 3
    build.then_flag = False


ARROWHEADS = ("triangle", "open", "stealth", "diamond", "oval", "none")
"""The kinds of arrowhead `start` and `end` give (docs/spec.md SS3.2):
PowerPoint's own line ends, `open` being its `arrow`, a V."""

# What draws a line with ends to put arrowheads on.
_HEADED = ("line", "arrow", "spline", "arc")


def arrowheads(shape: Shape) -> tuple[tuple[str, str | None], tuple[str, str | None]]:
    """The arrowhead at `shape`'s start and at its end, each as (kind,
    size): its own `start`/`end`, whatever `->`, `<-` and `<->` say, else
    their triangle, else none. A size is `small`, `large`, or None for
    medium."""
    return (shape.start_head or (("triangle" if shape.larrow else "none"), None),
            shape.end_head or (("triangle" if shape.rarrow else "none"), None))


# The objects that draw no line of their own, so `stroke` is an error on
# them (docs/spec.md SS3.1), each with how the error names it.
_NO_STROKE = {"text": "a text", "image": "an image", "move": "a move", "block": "a block"}


def _add_text(shape: Shape, text: str, flags: list[str], color: ast.Expr | None, ctx: _Ctx,
              href: str | None = None, mark: ast.ListMark | None = None) -> None:
    shape.texts.append((text, list(flags)))
    shape.text_marks.append(mark)
    shape.text_colors.append(_as_opaque(eval_expr(color, ctx), _NOT_FILLS["color"]) if color is not None else None)
    shape.text_links.append(check_link_target(href, "href") if href is not None else None)


def string_color(shape: Shape, i: int, slides: int | None = None) -> Color | None:
    """The color `shape.texts[i]` is drawn in: its own, else the object's.
    A string that links somewhere with no color of its own is drawn in the
    theme's hyperlink color instead (issue #91), in a deck of `slides`
    slides if given (see string_link())."""
    own = shape.text_colors[i] if i < len(shape.text_colors) else None
    if own is not None:
        return own
    return HYPERLINK_COLOR if string_link(shape, i, slides) is not None else shape.text_color


HYPERLINK_COLOR = Color(theme_slot="hlink")
"""The color PowerPoint draws a hyperlink in, whatever its text's own: the
theme's (checked)."""


def string_link(shape: Shape, i: int, slides: int | None = None) -> str | None:
    """Where `shape.texts[i]` links to, its `href` (issue #91), or None. In
    a deck of `slides` slides, if given, a link to a slide it lacks is left
    out, and the string drawn as one that links nowhere."""
    target = shape.text_links[i] if i < len(shape.text_links) else None
    if target is not None and slides is not None and (slide_number(target) or 0) > slides:
        return None
    return target


# ---------------------------------------------------------------------------
# Links (issue #91): `link` on an object, `href` on a string
# ---------------------------------------------------------------------------

SHOW_JUMPS = {"#next": "nextslide", "#previous": "previousslide", "#first": "firstslide", "#last": "lastslide"}
"""The slide-show jumps a link can make, by how a target names them, each
with the jump PowerPoint writes for it (`ppaction://hlinkshowjump?jump=`)."""

_SLIDE_NUMBER = re.compile(r"#([1-9][0-9]*)")


def check_link_target(target: str, word: str) -> str:
    """`target`, as `link` or `href` (`word`) gave it, if it is one: a
    slide-show jump (SHOW_JUMPS), a slide by its number (`#3`), or
    anything else that isn't empty, a URL or a file's path, written as
    given. Raises LayoutError otherwise."""
    if not target.strip():
        raise LayoutError(f"'{word}' needs a target: a URL, a file's path, or a slide such as #next or #3")
    if target.startswith("#") and target not in SHOW_JUMPS and _SLIDE_NUMBER.fullmatch(target) is None:
        raise LayoutError(f"unknown slide '{target}' after '{word}': use #next, #previous, #first, #last, "
                          f"or a slide's number, such as #3")
    return target


def slide_number(target: str) -> int | None:
    """The slide `target` names by its number (`#3`: 3), or None for any
    other target."""
    match = _SLIDE_NUMBER.fullmatch(target)
    return int(match.group(1)) if match else None


def _hand_down_links(shapes: list[Shape], owner: Shape | None = None) -> None:
    """Give each object drawn in a block with a `link`, `owner`, the
    block's, unless it has its own (issue #91): a PowerPoint group can't
    hold a link, and a block without `group` has no shape at all."""
    for shape in shapes:
        if shape.kind == "block":
            _hand_down_links(shape.sublist, shape if shape.link is not None else owner)
        elif shape.link is None and owner is not None and is_drawn(shape):
            shape.link, shape.link_owner = owner.link, owner


def written_links(shapes: list[Shape]) -> list[tuple[Shape, str, list[Shape]]]:
    """Each link in `shapes` (LayoutResult.shapes) as the source writes it
    (issue #91): the object it is written on, a block for one the block
    handed down; its target; and the objects drawn that link to it so, by
    their own `link` or `href`, in order. What a warning or an error about
    a link is about, once, however many objects it went to."""
    links: dict[tuple[int, str], tuple[Shape, str, list[Shape]]] = {}
    for shape in flatten_shapes(shapes):
        written = [(shape.link_owner or shape, shape.link)] if shape.link is not None else []
        written += [(shape, target) for target in shape.text_links if target is not None]
        for owner, target in written:
            _owner, _target, objects = links.setdefault((id(owner), target), (owner, target, []))
            if shape not in objects:
                objects.append(shape)
    return list(links.values())


def _warn_of_web_names(shapes: list[Shape], ctx: _Ctx) -> None:
    """Warn of a target that is a web site's name with no scheme, which
    PowerPoint would open as a file beside the deck (issue #91)."""
    for owner, target, objects in written_links(shapes):
        if target.lower().startswith("www."):
            ctx.warnings.append(LayoutWarning(
                f"{owner.name} links to '{target}', a file beside the deck: a web page needs "
                f"https:// in front of it", tuple(o.name or "" for o in objects)))


# The objects that stay round: width, height, radius and diameter each set
# all of their size (issue #68: a dot, as a circle).
_ROUND_KINDS = ("circle", "dot")


@_locating
def _apply_attribute(attr: ast.Attribute, shape: Shape, build: "_Build", ctx: _Ctx) -> None:
    if isinstance(attr, ast.LeadingDirection):
        name = getattr(attr.amount.abs, "name", None)
        if name in ast.LIST_STYLES and name not in ctx.vars:
            raise LayoutError(f"'{name}' is only valid on a string of an object with text in it (a box, a shape, a "
                              f"text, ...), not of {_a(shape.kind)}")
        length = _resolve_rel(attr.amount, ctx.vars["linewid"], ctx)
        _move_current_direction(build, shape, build.direction, length)
    elif isinstance(attr, ast.NumProperty) and shape.kind == "arc" and attr.name in ("radius", "diameter"):
        # An arc's radius is how far a bare arc goes each way: its width and
        # height, as arcrad sets them (pikchr's arc ignores its radius).
        scale = 2.0 if attr.name == "diameter" else 1.0
        shape.w = shape.h = _resolve_rel_current(attr.value, shape.w * scale, ctx) / scale
    elif isinstance(attr, ast.NumProperty):
        current = {"width": shape.w, "height": shape.h, "radius": shape.rad,
                   "diameter": shape.rad * 2, "thickness": shape.sw}[attr.name]
        value = _resolve_rel_current(attr.value, current, ctx)
        round_ = shape.kind in _ROUND_KINDS
        if attr.name == "width":
            shape.w = value
            if round_:
                shape.h, shape.rad = value, value / 2
        elif attr.name == "height":
            shape.h = value
            build.height_given = True
            if round_:
                shape.w, shape.rad = value, value / 2
        elif attr.name in ("radius", "diameter") and shape.kind == "oval":
            raise LayoutError(f"'{attr.name}' on an oval: its ends are always half circles, its radius half its "
                              f"shorter side; for other corners, draw a box with radius")
        elif attr.name == "radius":
            shape.rad = value
            if round_:
                shape.w = shape.h = value * 2
        elif attr.name == "diameter":
            shape.rad = value / 2
            if round_:
                shape.w = shape.h = value
        elif attr.name == "thickness":
            shape.sw = value
    elif isinstance(attr, ast.DashProperty):
        value = eval_expr(attr.value, ctx) if attr.value is not None else ctx.vars["dashwid"]
        if attr.name == "dashed":
            shape.dashed, shape.dotted = value, 0.0
        else:
            shape.dotted, shape.dashed = value, 0.0
    elif isinstance(attr, ast.ColorProperty):
        value = eval_expr(attr.value, ctx)
        if attr.name == "fill":
            shape.fill = _as_color(value)
            build.fill = attr
        else:
            shape.color = _as_opaque(value, _NOT_FILLS["stroke"])
    elif isinstance(attr, ast.Stroke):
        if shape.kind in _NO_STROKE:
            raise LayoutError(f"'stroke' is not valid on {_NO_STROKE[shape.kind]}: it draws no line")
        for sub in attr.attrs:
            _apply_attribute(sub, shape, build, ctx)
    elif isinstance(attr, ast.Justify):
        shape.just = attr.name
    elif isinstance(attr, ast.Anchor):
        if shape.kind not in _FRAMED_TEXT_KINDS and shape.kind != "text":
            raise LayoutError(f"'{attr.name}' sets an object's text at its {attr.name}: it's only valid on an object "
                              f"with text in it (a box, a shape, a text, ...), not {_a(shape.kind)}")
        shape.anchor = attr.name
    elif isinstance(attr, ast.BoolProperty):
        if attr.name == "cw":
            shape.cw = True
        elif attr.name == "ccw":
            shape.cw = False
        elif attr.name == "group":
            if shape.kind != "block":
                raise LayoutError(f"'group' is only valid on a block ([ ... ]), not {_a(shape.kind)}")
            shape.group = True
        elif attr.name == "aligned":
            if shape.kind not in _ALIGNED_KINDS:
                raise LayoutError(f"'aligned' turns a straight line's labels to its direction: it's only valid on "
                                  f"a line, an arrow or a move, not {_a(shape.kind)}")
            shape.aligned = True
        elif attr.name == "vertical":
            if shape.kind not in _FRAMED_TEXT_KINDS and shape.kind != "text":
                raise LayoutError(f"'vertical' is only valid on an object with text in it (a box, a shape, a text, "
                                  f"...), not {_a(shape.kind)}")
            shape.vertical = True
        elif attr.name == "wrap":
            if shape.kind not in _FRAMED_TEXT_KINDS and shape.kind != "text":
                raise LayoutError(f"'wrap' is only valid on an object with text in it (a box, a shape, a text, "
                                  f"...), not {_a(shape.kind)}")
            shape.wrap = True
        elif attr.name == "thick":
            shape.sw *= 1.5
        elif attr.name == "thin":
            shape.sw *= 0.67
        elif attr.name == "solid":
            shape.sw = ctx.vars["thickness"]
            shape.dashed = shape.dotted = 0.0
        elif attr.name == "invis":
            shape.sw = -0.00001
    elif isinstance(attr, ast.ArrowDirection):
        shape.larrow = attr.kind in ("left", "both")
        shape.rarrow = attr.kind in ("right", "both")
    elif isinstance(attr, ast.Arrowhead):
        written = " ".join(word for word in (attr.end, attr.kind, attr.size) if word)
        if shape.kind not in _HEADED:
            raise LayoutError(f"'{written}' is only valid on a line, an arrow, a spline or an arc, "
                              f"not {_a(shape.kind)}")
        if attr.kind not in ARROWHEADS:
            raise LayoutError(f"unknown arrowhead '{written}': "
                              f"use {', '.join(ARROWHEADS[:-1])} or {ARROWHEADS[-1]}")
        if attr.kind == "none" and attr.size is not None:
            raise LayoutError(f"'{written}': no arrowhead has no size")
        if attr.end == "start":
            shape.start_head = (attr.kind, attr.size)
        else:
            shape.end_head = (attr.kind, attr.size)
    elif isinstance(attr, ast.TextAttribute):
        _add_text(shape, attr.text, attr.flags, attr.color, ctx, attr.href, attr.mark)
    elif isinstance(attr, ast.Fit):
        build.fit = True
    elif isinstance(attr, ast.Behind):
        build.behind = resolve_object(attr.obj, ctx)
    elif isinstance(attr, ast.Alt):
        if shape.kind != "image":
            raise LayoutError("'alt' is only valid on an image")
        shape.alt_text = attr.text
    elif isinstance(attr, ast.Link):
        if shape.kind in NOT_RENDERED:
            raise LayoutError(f"'link' on {_a(shape.kind)}, which draws nothing to click")
        shape.link = check_link_target(attr.target, "link")
        build.link = attr
    elif isinstance(attr, ast.Adjust):
        _apply_adjust(shape, attr, ctx)
    elif isinstance(attr, ast.Tip):
        preset = _handled_preset(shape, "tip")
        if preset not in TIP_CALLOUTS:
            raise LayoutError(f"'tip' is only valid on a callout with a tip or a leader line "
                              f"(wedgeRectCallout, callout1, ...), not {preset}")
        shape.tip = eval_position(attr.position, ctx)
    elif isinstance(attr, ast.Rotate):
        _handled_preset(shape, "rotate")
        shape.rotate = _as_number(eval_expr(attr.degrees, ctx)) % 360
    elif isinstance(attr, ast.Flip):
        _handled_preset(shape, f"flip{attr.axis.upper()}")
        if attr.axis == "h":
            shape.flip_h = True
        else:
            shape.flip_v = True
    elif isinstance(attr, ast.At):
        build.at = eval_position(attr.position, ctx)
        build.with_edge = C
        build.with_pos = build.at
    elif isinstance(attr, ast.With):
        build.with_edge = attr.edge if attr.edge is not None else C
        build.with_pos = eval_position(attr.position, ctx)
    elif isinstance(attr, ast.Same):
        # Copies size, radius, and the full visual
        # style (not just dimensions) from the reference object.
        same_from = resolve_object(attr.obj, ctx) if attr.obj is not None else _find_same_class(ctx, shape.kind)
        if same_from is not None:
            if shape.kind not in LINE_LIKE:
                shape.w, shape.h = drawn_size(same_from)
                build.height_given = True
            shape.rad = same_from.rad
            shape.sw = same_from.sw
            shape.dashed = same_from.dashed
            shape.dotted = same_from.dotted
            shape.fill = same_from.fill
            shape.color = same_from.color
            shape.text_color = same_from.text_color
            shape.cw = same_from.cw
            if same_from.preset == shape.preset:
                shape.adjust = dict(same_from.adjust)
            if shape.kind == "shape":
                shape.rotate, shape.flip_h, shape.flip_v = same_from.rotate, same_from.flip_h, same_from.flip_v
            shape.larrow = same_from.larrow
            shape.rarrow = same_from.rarrow
            shape.start_head, shape.end_head = same_from.start_head, same_from.end_head
            shape.closed = same_from.closed
    elif isinstance(attr, ast.From_):
        pt = eval_position(attr.position, ctx)
        if build.path:
            # Re-base the whole path already built
            # from earlier movement attributes, rather than discarding it.
            dx, dy = pt[0] - build.path[0][0], pt[1] - build.path[0][1]
            build.path = [(x + dx, y + dy) for x, y in build.path]
        else:
            build.path = [pt]
        build.from_obj = _position_object_ref(attr.position, ctx)
        build.from_named = _named_object(attr.position, ctx)
    elif isinstance(attr, ast.To):
        pt = eval_position(attr.position, ctx)
        _append_segment(build, shape, pt, _position_object_ref(attr.position, ctx), _named_object(attr.position, ctx))
    elif isinstance(attr, ast.Then):
        build.then_flag = True
    elif isinstance(attr, ast.Close):
        shape.closed = True
    elif isinstance(attr, ast.Chop):
        build.chop = True
    elif isinstance(attr, ast.Attach):
        if shape.kind not in ("line", "arrow"):
            raise LayoutError(f"'attach' is only valid on a line or an arrow, not {_a(shape.kind)}")
        shape.attach = True
    elif isinstance(attr, ast.ConnectorPath):
        if attr.name not in CONNECTOR_PATHS:
            raise LayoutError(f"unknown connector form 'path {attr.name}': "
                              f"use {', '.join(CONNECTOR_PATHS[:-1])} or {CONNECTOR_PATHS[-1]}")
        build.connector_path = attr.name
    elif isinstance(attr, ast.GoDirection):
        build.direction = _DIR_CODE[attr.direction]
        if attr.even_with is not None:
            target = eval_position(attr.even_with, ctx)
            _move_even_with(build, shape, build.direction, target)
        else:
            default = ctx.vars["linewid"] if attr.direction in ("left", "right") else ctx.vars["lineht"]
            length = _resolve_rel(attr.amount, default, ctx) if attr.amount is not None else default
            _move_current_direction(build, shape, build.direction, length)
    elif isinstance(attr, ast.MoveHeading):
        default = ctx.vars["linewid"]
        length = _resolve_rel(attr.amount, default, ctx)
        angle = _HEADING_ANGLE.get(attr.edge, 0.0) if attr.edge is not None else eval_expr(attr.angle, ctx)
        start = build.path[-1] if build.path else _start_point(shape, build)
        rad = math.radians(angle)
        pt = (start[0] + length * math.sin(rad), start[1] + length * math.cos(rad))
        _append_segment(build, shape, pt, None)
    else:
        raise LayoutError(f"unsupported attribute: {type(attr).__name__}")


def _move_current_direction(build: "_Build", shape: Shape, direction: int, length: float) -> None:
    """Path-point bookkeeping for a direction move: a lone move
    merges into the current point (so "right 1 up 1" makes one diagonal
    point), but a repeated move on the same axis, or one after an explicit
    "then", starts a fresh point."""
    _ensure_start(build, shape)
    axis_bit = 2 if direction in (DIR_UP, DIR_DOWN) else 1
    if build.then_flag or build.mtpath == 3 or len(build.path) == 1:
        _new_point(build)
        build.then_flag = False
    if build.mtpath & axis_bit:
        _new_point(build)
    x, y = build.path[-1]
    if direction == DIR_UP:
        y += length
    elif direction == DIR_DOWN:
        y -= length
    elif direction == DIR_RIGHT:
        x += length
    else:
        x -= length
    build.path[-1] = (x, y)
    build.mtpath |= axis_bit


def _move_even_with(build: "_Build", shape: Shape, direction: int, target: tuple[float, float]) -> None:
    """Move in `direction` until aligned with
    `target` on the relevant axis -- same point-merge rules as a plain
    direction move, but snapping to an absolute coordinate."""
    _ensure_start(build, shape)
    axis_bit = 2 if direction in (DIR_UP, DIR_DOWN) else 1
    if build.then_flag or build.mtpath == 3 or len(build.path) == 1:
        _new_point(build)
        build.then_flag = False
    if build.mtpath & axis_bit:
        _new_point(build)
    x, y = build.path[-1]
    if axis_bit == 2:
        y = target[1]
    else:
        x = target[0]
    build.path[-1] = (x, y)
    build.mtpath |= axis_bit


def _find_same_class(ctx: _Ctx, kind: str) -> Shape | None:
    for shape in reversed(ctx.pool_stack[-1]):
        if shape.kind == kind:
            return shape
    return None


# ---------------------------------------------------------------------------
# Per-object and per-statement-list layout
# ---------------------------------------------------------------------------


def _set_exit(shape: Shape, direction: int) -> None:
    """Retroactively updates an already-placed
    object's exit point when the ambient direction changes after it."""
    shape.out_dir = direction
    if shape.kind in LINE_LIKE and not shape.closed:
        return
    shape.exit = shape.cx, shape.cy
    dx, dy = {DIR_RIGHT: (shape.w * 0.5, 0.0), DIR_LEFT: (-shape.w * 0.5, 0.0),
              DIR_UP: (0.0, shape.h * 0.5), DIR_DOWN: (0.0, -shape.h * 0.5)}[direction]
    shape.exit = (shape.cx + dx, shape.cy + dy)


def _layout_object(stmt: ast.ObjectStatement, direction: int, prev: Shape | None, ctx: _Ctx) -> tuple[Shape, Shape | None]:
    """Returns the finished shape, plus the object a `behind X` attribute
    (docs/spec.md SS3.1, ext) named, if any -- for `_layout_statements()`
    to place it correctly, since the shape isn't in any pool yet here."""
    base = stmt.base
    # Captured once, up front -- see Shape.text_sizes/.typeface -- rather
    # than read from ctx.vars again wherever text is drawn, by which
    # point a later object's own override may already have changed them.
    text_sizes_now = {name: _as_number(ctx.vars[name]) for name in ("small", "medium", "large")}
    typeface_now = _as_string(ctx.vars.get("typeface", ""), "typeface")
    lang_now = _as_lang(ctx.vars.get("lang", "ja-JP"))
    text_margin_now = _as_number(ctx.vars.get("margin", 0.0), "margin")
    text_vmargin_now = _as_number(ctx.vars.get("vmargin", 0.0), "vmargin")

    if isinstance(base, ast.BlockBase):
        ctx.scope_stack.append({})
        ctx.pool_stack.append([])
        local_shapes, _end_dir, local_bbox = _layout_statements(base.statements, direction, ctx)
        local_names = ctx.scope_stack.pop()
        ctx.pool_stack.pop()
        lx0, ly0, lx1, ly1 = local_bbox
        shape = Shape(kind="block", name=None, cx=(lx0 + lx1) / 2, cy=(ly0 + ly1) / 2,
                      w=lx1 - lx0, h=ly1 - ly0)
        shape.sublist = local_shapes
        shape.sublist_names = local_names
        local_center = (shape.cx, shape.cy)
        is_line = False
    elif isinstance(base, ast.TextBase):
        shape = Shape(kind="text", name=None, cx=0.0, cy=0.0, w=0.0, h=0.0,
                      sw=ctx.vars["thickness"], fill=ctx.vars["fill"], color=ctx.vars["stroke"],
                      text_color=ctx.vars["color"])
        _add_text(shape, base.text, base.flags, base.color, ctx, base.href, base.mark)
        is_line = False
    elif isinstance(base, ast.ShapeBase):
        shape = Shape(kind="shape", name=None, cx=0.0, cy=0.0, w=0.0, h=0.0,
                      sw=ctx.vars["thickness"], fill=ctx.vars["fill"], color=ctx.vars["stroke"],
                      text_color=ctx.vars["color"],
                      preset=_resolve_preset_name(base.preset))
        _init_class_defaults(shape, "shape", ctx)
        is_line = False
    elif isinstance(base, ast.ImageBase):
        shape = Shape(kind="image", name=None, cx=0.0, cy=0.0, w=0.0, h=0.0,
                      sw=ctx.vars["thickness"], fill=ctx.vars["fill"], color=ctx.vars["stroke"],
                      text_color=ctx.vars["color"],
                      image_path=_resolve_image_path(base.path, ctx.base_dir))
        is_line = False
    else:
        classname = base.classname
        shape = Shape(kind=classname, name=None, cx=0.0, cy=0.0, w=0.0, h=0.0,
                      sw=ctx.vars["thickness"], fill=ctx.vars["fill"], color=ctx.vars["stroke"],
                      text_color=ctx.vars["color"])
        _init_class_defaults(shape, classname, ctx)
        is_line = classname in LINE_LIKE

    shape.text_sizes = text_sizes_now
    shape.typeface = typeface_now
    shape.lang = lang_now
    shape.text_margin = text_margin_now
    shape.text_vmargin = text_vmargin_now
    shape.in_dir = direction
    shape.out_dir = direction

    if prev is None:
        shape.cx, shape.cy = 0.0, 0.0
        with_pos, with_edge = (0.0, 0.0), C
    else:
        shape.cx, shape.cy = prev.exit
        with_pos, with_edge = prev.exit, _OPPOSITE_EDGE[direction]

    ctx.current = shape
    build = _Build(direction=direction)
    for attr in stmt.attributes:
        _apply_attribute(attr, shape, build, ctx)
    ctx.current = None
    if build.link is not None and shape.kind == "text" and not shape.texts:
        raise LayoutError("'link' on a text with no strings, which draws nothing to click", build.link.where)
    if build.connector_path is not None:
        if not shape.attach:
            raise LayoutError(f"'path {build.connector_path}' is the form of an attached line's connector: "
                              f"it needs 'attach'")
        shape.connector_path = build.connector_path

    if shape.just is not None:
        # The renderer aligns each string by its own flags (see Shape.just).
        shape.texts = [(text, flags + [shape.just]) for text, flags in shape.texts]

    if build.at is not None:
        # A text's `ljust at P` puts its left edge at P (rjust: right);
        # the string itself still sits `margin` in from that edge.
        with_pos = build.at
        with_edge = {"ljust": W, "rjust": E}.get(shape.just, C) if shape.kind == "text" else C
    elif build.with_pos is not None:
        with_pos, with_edge = build.with_pos, build.with_edge

    if shape.vertical and any(flag in ("above", "below") for _text, flags in shape.texts for flag in flags):
        raise LayoutError("'above' and 'below' don't apply to vertical text: each string is a column of its own")

    _check_list(shape, ctx)
    if shape.anchor is not None:
        if shape.vertical:
            raise LayoutError(f"'{shape.anchor}' doesn't apply to vertical text")
        if any(flag in ("above", "below") for _text, flags in shape.texts for flag in flags):
            raise LayoutError(f"'above' and 'below' place text from the object's center, "
                              f"'{shape.anchor}' at its {shape.anchor}: use one or the other")

    if shape.wrap:
        _check_wrap(shape, build)
        if shape.texts and not build.height_given and shape.kind != "circle":
            _wrap_height(shape, ctx)
    if build.fit:
        _autosize_text(shape, ctx)

    shape.out_dir = build.direction

    if not is_line:
        if shape.kind == "image":
            _size_image(shape, ctx)
        elif (shape.w <= 0.0 or shape.h <= 0.0) and shape.texts:
            _autosize_text(shape, ctx)
        _round_oval(shape)
        if shape.texts:
            shape.text_dy, shape.text_split = _text_placement(shape, ctx)
        if shape.rotate:
            # The box the turned shape is drawn in (issue #26): its edges,
            # and where it goes, are where it is drawn.
            shape.drawn = (shape.w, shape.h)
            cos, sin = abs(math.cos(math.radians(shape.rotate))), abs(math.sin(math.radians(shape.rotate)))
            shape.w, shape.h = shape.w * cos + shape.h * sin, shape.w * sin + shape.h * cos
        ofst = shape.offset(with_edge)
        shape.cx = with_pos[0] - ofst[0]
        shape.cy = with_pos[1] - ofst[1]
        if shape.kind == "block":
            dx, dy = shape.cx - local_center[0], shape.cy - local_center[1]
            for child in shape.sublist:
                _translate(child, dx, dy)
        w2, h2 = shape.w / 2, shape.h / 2
        _set_exit(shape, shape.out_dir)
        dxin, dyin = {DIR_RIGHT: (-w2, 0.0), DIR_LEFT: (w2, 0.0), DIR_UP: (0.0, -h2), DIR_DOWN: (0.0, h2)}[shape.in_dir]
        shape.enter = (shape.cx + dxin, shape.cy + dyin)
    else:
        if len(build.path) < 2:
            # No move of its own: ahead its length, from `from P` if given.
            length = shape.w if direction in (DIR_RIGHT, DIR_LEFT) else shape.h
            if not build.path:
                build.path = [_start_point(shape, build)]
            _move_current_direction(build, shape, direction, length)
            if shape.kind == "arc":
                # A bare arc turns, as pikchr's does: right going clockwise,
                # left counterclockwise, to end diagonally from its start;
                # and the next object goes the way it turned.
                shape.out_dir = (direction + (1 if shape.cw else 3)) % 4
                length = shape.w if shape.out_dir in (DIR_RIGHT, DIR_LEFT) else shape.h
                _move_current_direction(build, shape, shape.out_dir, length)
        if shape.kind == "arc" and (len(build.path) > 2 or shape.closed):
            raise LayoutError("an arc is one curve, from its start to its end: it takes no `then` "
                              "or `close`; draw a path that turns more than once as a line or a spline")
        if build.chop:
            if build.seg_objs and build.seg_objs[-1] is not None:
                build.path[-1] = chop_point(build.seg_objs[-1], build.path[-2])
            if build.from_obj is not None:
                build.path[0] = chop_point(build.from_obj, build.path[1])
        if build.fill is not None and not shape.closed:
            # Issue #53: written and ignored, it would look as if it worked.
            hint = ("an arc can't be closed: leave `fill` out" if shape.kind == "arc"
                    else f"write `close` on this {shape.kind}, or leave `fill` out")
            raise LayoutError(f"'fill' fills a closed line: {hint}", build.fill.where)
        if shape.closed and build.path[0] != build.path[-1]:
            build.path.append(build.path[0])
        if shape.connector_path in ("elbow", "curved"):
            build.path = _elbow_path(build.path, (build.from_named, build.seg_named[-1] if build.seg_named else None),
                                     ctx)
            shape.routed = _is_elbow(build.path)
        if shape.aligned and len(build.path) != 2:
            raise LayoutError(f"'aligned' turns a straight line's labels to its direction, and this one has "
                              f"{len(build.path) - 1} segments: draw it as one, or leave 'aligned' out")
        shape.label_width = max(
            (ctx.metrics.text_width(text, flags, shape.text_sizes, shape.typeface, shape.lang)
             for text, flags in shape.texts),
            default=0.0,
        )
        shape.path = build.path
        shape.enter, shape.exit = build.path[0], build.path[-1]
        shape.ends_named = (build.from_named, build.seg_named[-1] if build.seg_named else None)
        x0, y0, x1, y1 = shape.bbox
        shape.cx, shape.cy = (x0 + x1) / 2, (y0 + y1) / 2
        shape.w, shape.h = x1 - x0, y1 - y0

    return shape, build.behind


def _layout_statements(
    statements: list[ast.Statement], direction: int, ctx: _Ctx
) -> tuple[list[Shape], int, tuple[float, float, float, float]]:
    shapes: list[Shape] = []
    prev: Shape | None = None
    # Default names (docs/spec.md SS3.1, ext): "<class> <n>", n = this
    # kind's ordinal *in this scope* -- a fresh count per _layout_statements()
    # call, so numbering restarts inside each block, same as `ctx.pool_stack`.
    class_counts: dict[str, int] = {}

    def _place(shape: Shape, behind_target: Shape | None) -> None:
        """Append `shape` to this scope's pool -- at the end (source-order
        z-order, the default), or immediately before `behind_target`
        (docs/spec.md SS3.1, ext: `behind X`). Finds `behind_target` by
        identity, not `list.index()`'s `==` -- `Shape` is a plain
        (unfrozen) dataclass, so two structurally-identical shapes (e.g.
        two bare `box`es before either gets a distinguishing attribute)
        compare equal, and `index()` would silently insert before the
        wrong one of them."""
        if behind_target is None:
            shapes.append(shape)
            ctx.pool_stack[-1].append(shape)
        else:
            shapes.insert(_index_by_identity(shapes, behind_target), shape)
            pool = ctx.pool_stack[-1]
            pool.insert(_index_by_identity(pool, behind_target), shape)

    for stmt in statements:
        try:
            prev, direction = _layout_statement(stmt, direction, prev, ctx, _place, class_counts)
        except LayoutError as e:
            _locate(e, stmt)
            raise

    if shapes:
        x0 = min(s.bbox[0] for s in shapes)
        y0 = min(s.bbox[1] for s in shapes)
        x1 = max(s.bbox[2] for s in shapes)
        y1 = max(s.bbox[3] for s in shapes)
        bbox = (x0, y0, x1, y1)
    else:
        bbox = (0.0, 0.0, 0.0, 0.0)
    return shapes, direction, bbox


def _layout_statement(
    stmt: ast.Statement, direction: int, prev: Shape | None, ctx: _Ctx, place, class_counts: dict[str, int]
) -> tuple[Shape | None, int]:
    """One statement of _layout_statements(), which gives its `place` for
    a new object and its `class_counts`: the object before the next
    statement, and the direction then."""
    if isinstance(stmt, ast.DirectionStatement):
        direction = _DIR_CODE[stmt.direction]
        if prev is not None:
            _set_exit(prev, direction)
        return prev, direction
    if isinstance(stmt, ast.AssignStatement):
        _eval_assignment(stmt, ctx)
        return prev, direction
    if isinstance(stmt, ast.LabelPosition):
        pt = eval_position(stmt.position, ctx)
        shape = Shape(kind="point", name=stmt.label, cx=pt[0], cy=pt[1], w=0.0, h=0.0,
                      enter=pt, exit=pt, in_dir=direction, out_dir=direction)
        place(shape, None)
        ctx.scope_stack[-1][stmt.label] = shape
        return shape, direction
    if isinstance(stmt, ast.ObjectStatement):
        shape, behind_target = _layout_object(stmt, direction, prev, ctx)
        shape.where = stmt.where
        # Counts every object of this kind, labeled or not (matching
        # NthRef's own pool-filter-by-kind in resolve_object() above),
        # so a default name's ordinal always agrees with what "Nth
        # <class>" would address, even with labeled objects in between.
        class_counts[shape.kind] = class_counts.get(shape.kind, 0) + 1
        if stmt.label:
            shape.name = stmt.label
            ctx.scope_stack[-1][stmt.label] = shape
        else:
            shape.name = f"{shape.kind} {class_counts[shape.kind]}"
        if is_drawn(shape) or shape.group:
            shape.name = _unique_name(shape.name, ctx)
        shape.behind = behind_target
        _resolve_handles(shape, ctx)
        _check_text_overflow(shape, shape.name if stmt.label else None, ctx)
        _check_list_alignment(shape, shape.name if stmt.label else None, ctx)
        _check_unoutlined(shape, ctx)
        place(shape, behind_target)
        return shape, shape.out_dir
    raise LayoutError(f"unsupported statement: {type(stmt).__name__}")


def _unique_name(name: str, ctx: _Ctx) -> str:
    """`name`, or if a drawn object already has it (the same label in two
    blocks, or a default name), `name-2`, `name-3`, ... the first that no
    drawn object has (docs/spec.md SS3.1, issue #21): each shape on the
    slide has a name of its own. A label can't have a `-`, so the name it
    moves on to is never one."""
    if name in ctx.names:
        n = 2
        while f"{name}-{n}" in ctx.names:
            n += 1
        name = f"{name}-{n}"
    ctx.names.add(name)
    return name


def is_drawn(shape: Shape) -> bool:
    """Whether `shape` is drawn as a shape of its own: not a block, whose
    objects are drawn in its place, nor a `move` or a place
    (`NOT_RENDERED`), nor a `text` with no strings, which would be an
    empty shape nobody sees, only clutter in PowerPoint's Selection Pane
    (docs/spec.md SS3.1, issue #36). Each is still laid out, and can be
    referred to."""
    if shape.kind == "block" or shape.kind in NOT_RENDERED:
        return False
    return shape.kind != "text" or bool(shape.texts)


def flatten_shapes(shapes: list[Shape]) -> list[Shape]:
    """Every drawable shape in `shapes`, recursively -- a "block" shape
    (docs/spec.md SS3.1, ext) contributes its `sublist`'s own drawable
    shapes in its place, not itself, and what else isn't drawn
    (is_drawn()) -- a `move`, a place, a `text` with no strings -- is
    dropped. `LayoutResult.shapes` keeps
    the *tree* (a block shape and its `sublist` intact), mirroring the
    source's own nesting even though a renderer flattens it back out when
    drawing (SS3.1: a block is a source-level grouping construct, and a
    PowerPoint group only with `group`); this is for callers that just
    need every eventual drawn shape regardless of nesting -- bounding-box
    math, mainly."""
    out: list[Shape] = []
    for shape in shapes:
        if shape.kind == "block":
            out.extend(flatten_shapes(shape.sublist))
        elif is_drawn(shape):
            out.append(shape)
    return out


# ---------------------------------------------------------------------------
# Attached lines (issue #18): a line's ends on objects' connection sites
# ---------------------------------------------------------------------------

CONNECTOR_PATHS = ("straight", "elbow", "curved")
"""The forms an attached line's connector takes (`path NAME`)."""

SITE_TOLERANCE = 0.01
"""How near (inches) a line's end must be to a connection site to attach
to it. It is never moved onto one: that would change the drawing."""


def _a(word: str) -> str:
    return f"{'an' if word[0] in 'aeiou' else 'a'} {word}"


def connection_sites(shape: Shape) -> list[tuple[float, float]]:
    """Where a connector's end can attach to `shape`, in the order a
    connector numbers them: its preset's sites (text_area), or a
    picture's four, at the middles of its sides; none for what isn't drawn
    as a shape (a line, a point, a move, a block, a text with no
    strings)."""
    return [site for site, _direction in _sites(shape)]


def _sites(shape: Shape) -> list[tuple[tuple[float, float], tuple[int, int]]]:
    """connection_sites(), each with the direction a connector leaves it
    in (y up), its angle to the nearest of right, up, left and down: an
    elbow connector leaves along an axis."""
    preset = "rect" if shape.kind == "image" else preset_of(shape)
    if preset is None or not is_drawn(shape):
        return []
    w, h = drawn_size(shape)
    left, top = shape.cx - w / 2, shape.cy + h / 2
    out = []
    for x, y, angle in _connection_sites(preset, w, h, shape.adjust):
        # Clockwise from the right, y down; turned with the shape (turn()),
        # which a flip mirrors.
        if shape.flip_h:
            angle = 180 - angle
        if shape.flip_v:
            angle = -angle
        quarter = round((angle + shape.rotate) / 90) % 4
        [site] = turn(shape, [(left + x, top - y)])
        out.append((site, ((1, 0), (0, -1), (-1, 0), (0, 1))[quarter]))
    return out


def _what_draws_nothing(obj: Shape) -> str:
    """What `obj`, which has no connection sites, is, for a warning."""
    return "a text with no strings" if obj.kind == "text" else _a(obj.kind)


def _site_at(sites: list[tuple[float, float]], pt: tuple[float, float]) -> int | None:
    near = [(math.dist(site, pt), i) for i, site in enumerate(sites)]
    return min(near)[1] if near and min(near)[0] <= SITE_TOLERANCE else None


def _site_name(obj: Shape, site: tuple[float, float]) -> str:
    """How the source would name a connection site: an edge point, or
    else its coordinates."""
    for edge in (N, NE, E, SE, S, SW, W, NW):
        if math.dist(obj.edge_point(edge), site) <= SITE_TOLERANCE:
            return f"{obj.name}.{edge}" if obj.name and " " not in obj.name else f"the .{edge} of {obj.name}"
    return f"({site[0]:.2f}, {site[1]:.2f})"


def _attach_lines(shapes: list[Shape], ctx: _Ctx) -> None:
    """Attach each `attach` line's ends to the connection sites they lie
    on, once the whole diagram is laid out (in `A: box; arrow attach;
    B: box`, B is placed after the arrow). An end attaches to the object
    its `from` or `to` names, or else to the one object with a site
    there; an end that can't is a warning and stays unattached, and a line
    with neither end on an object is an error. `shapes` are the drawn
    ones (flatten_shapes())."""
    objects = [s for s in shapes if s.kind not in LINE_LIKE]
    for line in shapes:
        if not line.attach:
            continue
        assert line.path is not None
        attached: list[tuple[Shape, int] | None] = [None, None]
        on_an_object = False
        for i, (which, pt) in enumerate((("start", line.path[0]), ("end", line.path[-1]))):
            named = line.ends_named[i]
            if named is not None:
                on_an_object = True
                candidates = [named]
            else:
                candidates = [o for o in objects if _site_at(connection_sites(o), pt) is not None]
                if not candidates:
                    # On an object's outline, but on none of its sites: the smallest.
                    on = [o for o in objects if _on_outline(o, pt)]
                    candidates = sorted(on, key=lambda o: o.w * o.h)[:1]
                on_an_object = on_an_object or bool(candidates)
            if not candidates:
                continue
            if len(candidates) > 1:
                names = " and ".join(o.name or "" for o in candidates)
                ctx.warnings.append(LayoutWarning(
                    f"{line.name}'s {which} is on a connection site of both {names}, so it isn't attached: "
                    f"name the one to attach to in its {'from' if i == 0 else 'to'}",
                    (line.name or "", *(o.name or "" for o in candidates))))
                continue
            obj = candidates[0]
            sites = connection_sites(obj)
            if not sites:
                ctx.warnings.append(LayoutWarning(
                    f"{line.name}'s {which} is on {obj.name}, {_what_draws_nothing(obj)}, which nothing attaches to: "
                    f"it isn't attached", (line.name or "", obj.name or "")))
                continue
            idx = _site_at(sites, pt)
            if idx is None:
                nearest = min(sites, key=lambda site: math.dist(site, pt))
                ctx.warnings.append(LayoutWarning(
                    f"{line.name}'s {which} isn't on a connection site of {obj.name}, so it isn't attached: "
                    f"end it at {_site_name(obj, nearest)}, the nearest", (line.name or "", obj.name or "")))
                continue
            attached[i] = (obj, idx)
        if not on_an_object:
            raise LayoutError(f"'attach' on {line.name}: neither of its ends is on an object", line.where)
        if line.connector_path in ("elbow", "curved") and not line.routed:
            ctx.warnings.append(LayoutWarning(
                f"{line.name} isn't a route {_a(line.connector_path)} connector can take, with a slanted segment "
                f"or more than four bends: it is written as drawn, not attached", (line.name or "",)))
            continue
        if line.connector_path == "straight" and len(line.path) != 2:
            ctx.warnings.append(LayoutWarning(
                f"{line.name} has {len(line.path) - 1} segments, and a straight connector has one: it is "
                f"written as drawn, not attached; with `path elbow`, a path that turns at right angles "
                f"attaches", (line.name or "",)))
            continue
        line.attached = (attached[0], attached[1])


def _elbow_path(path: list[tuple[float, float]], named: tuple[Shape | None, Shape | None],
                ctx: _Ctx) -> list[tuple[float, float]]:
    """An attached line's path with `path elbow`, or `path curved`, which is
    drawn along it: between two points, the route PowerPoint's elbow
    connector takes between the sites they're on
    (elbow.route()); a path of several points as it stands, its straight
    runs merged. Routed as the line is laid out, so that what refers to it
    later finds it routed: each end's site is on the object its `from` or
    `to` names, or else on one laid out before it. An end on neither, as
    one on an object placed after the line, is taken to meet it head on."""
    if len(path) != 2:
        return _merge_runs(path)
    placed = [s for s in flatten_shapes([s for pool in ctx.pool_stack for s in pool]) if s.kind not in LINE_LIKE]
    start, end = path
    ends = []
    for pt, obj, toward in ((start, named[0], end), (end, named[1], start)):
        site = None
        for o in [obj] if obj is not None else placed:
            site = next(((o, d) for p, d in _sites(o) if math.dist(p, pt) <= SITE_TOLERANCE), None)
            if site is not None:
                break
        if site is not None:
            o, direction = site
            ends.append((direction, o.bbox))
        else:
            dx, dy = toward[0] - pt[0], toward[1] - pt[1]
            direction = (1 if dx >= 0 else -1, 0) if abs(dx) >= abs(dy) else (0, 1 if dy >= 0 else -1)
            ends.append((direction, (pt[0], pt[1], pt[0], pt[1])))
    (start_dir, start_box), (end_dir, end_box) = ends
    routed = _elbow_route(start, start_dir, end, end_dir, start_box, end_box)
    return routed if routed is not None else path


def _merge_runs(path: list[tuple[float, float]]) -> list[tuple[float, float]]:
    """`path` without repeated points or points in the middle of a straight run."""
    out = [path[0]]
    for p in path[1:]:
        if math.dist(p, out[-1]) > 1e-9:
            out.append(p)
    i = 1
    while i < len(out) - 1:
        (ax, ay), (bx, by), (cx, cy) = out[i - 1], out[i], out[i + 1]
        if abs((bx - ax) * (cy - by) - (by - ay) * (cx - bx)) < 1e-12:
            out.pop(i)
        else:
            i += 1
    return out


def _is_elbow(path: list[tuple[float, float]]) -> bool:
    """Whether an elbow connector can take `path`: horizontal and vertical
    segments, turning at most four times."""
    segments = list(zip(path, path[1:]))
    return 1 <= len(segments) <= 5 and all(abs(p[0] - q[0]) < 1e-9 or abs(p[1] - q[1]) < 1e-9 for p, q in segments)


def _on_outline(obj: Shape, pt: tuple[float, float]) -> bool:
    """Whether `pt` is on `obj`'s outline, within SITE_TOLERANCE: its
    ellipse or diamond, or else its box."""
    w2, h2 = obj.w / 2, obj.h / 2
    if w2 <= 0 or h2 <= 0:
        return False
    dx, dy = abs(pt[0] - obj.cx), abs(pt[1] - obj.cy)
    preset = preset_of(obj)
    if preset == "ellipse":
        return abs(math.hypot(dx / w2, dy / h2) - 1) * min(w2, h2) <= SITE_TOLERANCE
    if preset == "diamond":
        return abs(dx / w2 + dy / h2 - 1) * min(w2, h2) <= SITE_TOLERANCE
    t = SITE_TOLERANCE
    return dx <= w2 + t and dy <= h2 + t and (dx >= w2 - t or dy >= h2 - t)


def resolve_layout(
    doc: ast.Document,
    metrics: FontMetrics | None = None,
    image_metrics: ImageMetrics | None = None,
    base_dir: str = ".",
    settings_text: str | None = None,
    settings_base_dir: str = ".",
    template_defaults: dict[str, PikValue] | None = None,
    settings_file: str = "<settings>",
) -> LayoutResult:
    """Resolve a parsed pik :class:`~pikslide.pik.ast.Document` into concrete,
    ready-to-render geometry. See the module docstring for what this
    pragmatic layout engine does and does not faithfully reproduce.

    `metrics`, if given, is used to size "fit" objects from their actual
    text content instead of the built-in charwid/charht approximation --
    pass a renderer-specific FontMetrics (e.g. pptx_writer.PilFontMetrics)
    to get "fit" sizes that track what will actually be drawn.

    `base_dir` is the source file's own directory (docs/spec.md SS3.5): an
    `image` object's path is resolved against it, and rejected if it
    escapes it. `image_metrics`, if given, overrides how an image's
    natural size is read (default: Pillow, directly).

    `settings_text`, if given, is a template's settings file (docs/spec.md
    SS3.8), read after the prelude and before `doc` itself, so its
    definitions override the prelude's and the program's override its in
    turn; `settings_base_dir` is the directory its own `include`s (if any)
    resolve against, and `settings_file` its path, for its errors.

    `template_defaults`, if given, are variables a `--template` itself sets
    (docs/spec.md SS3.8: its theme's default shape's text insets, as
    `margin`/`vmargin`), assigned after the prelude and before the
    settings file."""
    ctx = _Ctx(metrics, image_metrics, base_dir, settings_text, settings_base_dir, template_defaults, settings_file)
    shapes, _direction, _bbox = _layout_statements(doc.statements, DIR_RIGHT, ctx)
    flat = flatten_shapes(shapes)
    _attach_lines(flat, ctx)
    _hand_down_links(shapes)
    _warn_of_web_names(shapes, ctx)
    if flat:
        x0 = min(s.bbox[0] for s in flat)
        y0 = min(s.bbox[1] for s in flat)
        x1 = max(s.bbox[2] for s in flat)
        y1 = max(s.bbox[3] for s in flat)
        bbox = (x0, y0, x1, y1)
    else:
        bbox = (0.0, 0.0, 0.0, 0.0)
    text_sizes = {name: _as_number(ctx.vars[name]) for name in ("small", "medium", "large")}
    typeface = _as_string(ctx.vars.get("typeface", ""), "typeface")
    layout_name = _as_string(ctx.vars.get("layout", ""), "layout")
    return LayoutResult(
        shapes=shapes, bbox=bbox, text_sizes=text_sizes, typeface=typeface, layout_name=layout_name,
        warnings=list(ctx.warnings),
    )
