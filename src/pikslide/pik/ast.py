"""Abstract syntax tree produced by :func:`pikslide.pik.parser.parse`.

A :class:`Document` holds a list of :class:`Statement` nodes,
and an :class:`ObjectStatement` whose base is a :class:`BlockBase`
(``[ ... ]``) recursively holds another such list -- so a ``[...]``
grouping is the point where the tree actually branches.

Numeric expressions, positions and attributes are kept as small,
un-evaluated node trees (e.g. ``BinOp``, ``DirectionOffset``) rather than
being resolved to final coordinates: resolving them requires the
layout engine (default sizes, "current position/direction" state,
variable scope, etc.), which is a later stage in the pik -> PPTX/SVG
pipeline, not part of the tree-building stage.
"""

from __future__ import annotations

from dataclasses import dataclass, field
from typing import NamedTuple


class Where(NamedTuple):
    """Where in the source a node starts (docs/spec.md SS5): its `line`,
    and `pos` and `file` as its first token has them -- a character
    offset into that file's text, and the file, None for the main source.

    The parser sets it on each statement, expression, reference, place,
    position and attribute, as `node.where`: not a dataclass field, so a
    tree compares and dumps the same wherever it was written. A node the
    parser didn't make has None, its class's."""

    line: int
    pos: int
    file: str | None


# ---------------------------------------------------------------------------
# Expressions
# ---------------------------------------------------------------------------


class Expr:
    """Base class for arithmetic expression nodes."""

    where = None


@dataclass
class Num(Expr):
    value: float


@dataclass
class Var(Expr):
    name: str


@dataclass
class BinOp(Expr):
    op: str  # '+', '-', '*', '/'
    left: Expr
    right: Expr


@dataclass
class UnaryOp(Expr):
    op: str  # '+' or '-'
    operand: Expr


@dataclass
class FuncCall(Expr):
    name: str  # 'abs', 'cos', 'int', 'sin', 'sqrt', 'atan2', 'max', 'min'
    args: list[Expr]


@dataclass
class Dist(Expr):
    p1: "Position"
    p2: "Position"


@dataclass
class PlaceCoord(Expr):
    """``place.x`` or ``place.y``."""

    place: "Place"
    axis: str  # 'x' or 'y'


@dataclass
class ObjectProp(Expr):
    """``object.width``, ``object.dashed``, ``object.color`` etc."""

    obj: "ObjectRef"
    prop: str


# ---------------------------------------------------------------------------
# Value literals (pikslide ext: colors and strings, see docs/spec.md SS2)
#
# A color is a value of its own type, not a number (see docs/grammar.md,
# Colors). These nodes are reused as `Expr` for the same reason
# `ColorName` used to be: `AssignStatement.value`/`ColorProperty.value` are
# typed `Expr` and a color or string is exactly as much "not really
# arithmetic" as a bare color name was.
# ---------------------------------------------------------------------------


@dataclass
class HexColor(Expr):
    """A ``0xRRGGBB`` literal -- a color value, not a number (ext)."""

    rgb: int


@dataclass
class ThemeColor(Expr):
    """``theme "slot"`` (ext) -- an OOXML schemeClr reference by slot name,
    e.g. ``theme "accent1"``."""

    slot: str


@dataclass
class NoColor(Expr):
    """``none`` or ``off`` used as a color value (ext): no color."""


@dataclass
class ColorMod(Expr):
    """``base lighter|darker|transparent expr%`` (ext): PowerPoint's own
    color-swatch adjustment, or a fill's transparency (issue #119),
    applicable to any color (a theme color, an RGB color, or a variable
    holding one)."""

    base: Expr
    op: str  # 'lighter', 'darker' or 'transparent'
    amount: Expr


@dataclass
class StrLit(Expr):
    """A STRING literal used as a whole value (ext), e.g.
    ``typeface = "BIZ UDPゴシック"``. Not arithmetic; valid only as an
    assignment's right-hand side (docs/grammar.md: ``value ::= STRING | ...``)."""

    value: str


# ---------------------------------------------------------------------------
# Object references / places / positions
# ---------------------------------------------------------------------------


class ObjectRef:
    """Base class for ways of referring to a previously-defined object."""

    where = None


@dataclass
class ThisRef(ObjectRef):
    """``this`` -- the object currently being defined."""


@dataclass
class NameRef(ObjectRef):
    path: list[str]  # PLACENAME(.PLACENAME)*


@dataclass
class NthRef(ObjectRef):
    ordinal: int  # positive = Nth, negative = Nth-to-last ("last" == -1)
    classname: str | None  # None means an unnamed "[...]" block object
    container: ObjectRef | None = None  # set for "nth OF|IN object"


class Place:
    """Base class for a 2-D place reference used inside a Position."""

    where = None


@dataclass
class ObjectEdge(Place):
    obj: ObjectRef
    edge: str | None = None  # e.g. 'n', 'ne', 'center', 'start', 'end'


@dataclass
class NthVertex(Place):
    ordinal: int
    obj: ObjectRef


class Position:
    """Base class for a symbolic 2-D position expression."""

    where = None


@dataclass
class Coord(Position):
    x: Expr
    y: Expr


@dataclass
class PlacePosition(Position):
    place: Place


@dataclass
class OffsetPosition(Position):
    """``place + (dx, dy)`` or ``place - (dx, dy)``."""

    base: Place
    op: str  # '+' or '-'
    dx: Expr
    dy: Expr


@dataclass
class XYFromPositions(Position):
    """``(xpos, ypos)`` -- x is taken from the first, y from the second."""

    x_from: Position
    y_from: Position


@dataclass
class Between(Position):
    fraction: Expr
    p1: Position
    p2: Position


@dataclass
class DirectionOffset(Position):
    """``expr ABOVE|BELOW|LEFT OF|RIGHT OF position``."""

    direction: str  # 'above', 'below', 'left of', 'right of'
    distance: Expr
    base: Position


@dataclass
class HeadingOffset(Position):
    """``expr HEADING edge OF position`` or ``expr HEADING expr FROM position``."""

    distance: Expr
    edge: str | None  # compass edge point name, or None if angle is given
    angle: Expr | None  # explicit heading angle in degrees, or None if edge is given
    base: Position


# ---------------------------------------------------------------------------
# Attributes
# ---------------------------------------------------------------------------


class Attribute:
    """Base class for one item in an object's attribute list."""

    where = None


@dataclass
class RelExpr:
    """An absolute value, or a percentage of the current value."""

    abs: Expr | None = None
    percent: Expr | None = None
    where = None  # not a field: see Where


@dataclass
class LeadingDirection(Attribute):
    """The distance leading an attribute list with no direction keyword,
    e.g. the ``150%`` in ``arrow 150%`` (moves in the current direction)."""

    amount: RelExpr


@dataclass
class NumProperty(Attribute):
    name: str  # 'width', 'height', 'radius', 'diameter', 'thickness'
    value: RelExpr


@dataclass
class DashProperty(Attribute):
    name: str  # 'dashed' or 'dotted'
    value: Expr | None


@dataclass
class ColorProperty(Attribute):
    name: str  # 'fill'; inside a Stroke: 'stroke'
    value: Expr


@dataclass
class GoDirection(Attribute):
    direction: str  # 'up', 'down', 'left', 'right'
    amount: RelExpr | None = None
    even_with: Position | None = None


@dataclass
class MoveHeading(Attribute):
    keyword: str  # 'then' or 'go'
    amount: RelExpr
    edge: str | None = None
    angle: Expr | None = None


@dataclass
class Close(Attribute):
    pass


@dataclass
class Chop(Attribute):
    pass


@dataclass
class From_(Attribute):
    position: Position


@dataclass
class To(Attribute):
    position: Position


@dataclass
class Then(Attribute):
    pass


@dataclass
class BoolProperty(Attribute):
    name: str  # 'cw', 'ccw'; inside a Stroke: 'thick', 'thin', 'solid', 'invis'


@dataclass
class ArrowDirection(Attribute):
    kind: str  # 'left', 'right', 'both'


@dataclass
class Arrowhead(Attribute):
    """``start KIND [SIZE]`` or ``end KIND [SIZE]`` (ext, issue #36): the
    arrowhead at that end of a line, whatever `->`, `<-` or `<->` say.
    KIND is checked in the layout stage."""

    end: str  # 'start', 'end'
    kind: str  # 'triangle', 'open', 'stealth', 'diamond', 'oval', 'none'
    size: str | None = None  # 'small', 'large', or None for medium


@dataclass
class ListMark:
    """``bullet`` / ``number`` on a string (docs/spec.md SS3.3): the mark
    it has as an item of a list."""

    kind: str  # 'bullet', 'number'
    style: str = ""  # '' (the default), or a word of LIST_STYLES[kind]
    level: int = 1


LIST_STYLES = {
    "bullet": ("circle", "square", "box", "diamond", "arrow", "check"),
    "number": ("paren", "circled", "alpha", "roman"),
}
LIST_LEVELS = 5


@dataclass
class TextAttribute(Attribute):
    """One of an object's strings, with its string attributes
    (docs/grammar.md, Objects): `flags` are the slot/size/style words
    ('above', 'below', 'center', 'small', 'bold', ...), `color` its own
    `color` if given (None: the object's text color), and `href` where it
    links to, if anywhere (issue #91), and `mark` its bullet or number, if
    it has one."""

    text: str
    flags: list[str]
    color: Expr | None = None
    href: str | None = None
    mark: ListMark | None = None


@dataclass
class Justify(Attribute):
    """``ljust`` / ``rjust``: an object attribute, applying to all of the
    object's strings at once (docs/spec.md SS3.1)."""

    name: str  # 'ljust', 'rjust'


@dataclass
class Anchor(Attribute):
    """``top`` / ``bottom``: an object attribute, setting all of the
    object's strings at the top or the bottom of its text area
    (docs/spec.md SS3.3)."""

    name: str  # 'top', 'bottom'


@dataclass
class Stroke(Attribute):
    """``stroke stroke-attr...`` (docs/grammar.md, Objects): the look of
    an object's line or outline. `attrs` are the ColorProperty
    ('stroke'), NumProperty ('thickness'), DashProperty and BoolProperty
    ('thick', 'thin', 'solid', 'invis') it groups, in order."""

    attrs: list[Attribute]


@dataclass
class Fit(Attribute):
    pass


@dataclass
class Behind(Attribute):
    obj: ObjectRef


@dataclass
class Adjust(Attribute):
    """``adjust NAME VALUE`` (ext, issue #20): one of a preset shape's
    handles, by the name pikslide gives it (`head.length`, a length) or by
    the preset's own (`adj1`, a value as OOXML writes it). Checked against
    the preset in the layout stage."""

    name: str
    value: RelExpr


@dataclass
class Tip(Attribute):
    """``tip at POSITION`` (ext, issue #20): the point a callout points at,
    which the layout stage turns into the preset's adjust values."""

    position: Position


@dataclass
class Rotate(Attribute):
    """``rotate DEGREES`` (ext, issue #26): turns a preset shape clockwise
    about its center, as PowerPoint's rotation does."""

    degrees: Expr


@dataclass
class Flip(Attribute):
    """``flipH`` / ``flipV`` (ext, issue #26): mirrors a preset shape left
    to right ("h") or top to bottom ("v") in its box."""

    axis: str


@dataclass
class Attach(Attribute):
    """``attach`` (ext, issue #18): a line's ends attach to the objects
    they lie on, so that it is written as a connector."""


@dataclass
class ConnectorPath(Attribute):
    """``path NAME`` (ext, issue #18): the form of an attached line's
    connector, `straight`, `elbow` or `curved`. Checked in the layout
    stage."""

    name: str


@dataclass
class Alt(Attribute):
    """``alt STRING`` (ext, docs/spec.md SS3.5): an image's accessibility
    description. Valid only on `image`; enforced in the layout stage,
    since the grammar alone can't express that constraint."""

    text: str


@dataclass
class Link(Attribute):
    """``link STRING`` (ext, issue #91): where the object links to, as a
    click target in a slide show. Checked in the layout stage."""

    target: str


@dataclass
class At(Attribute):
    position: Position


@dataclass
class With(Attribute):
    edge: str | None
    position: Position


@dataclass
class Same(Attribute):
    obj: ObjectRef | None = None


# ---------------------------------------------------------------------------
# Statements
# ---------------------------------------------------------------------------


class Statement:
    """Base class for a single top-level or block-level statement."""

    where = None


class Basetype:
    """Base class for the un-labeled, un-attributed core of a statement."""

    where = None


@dataclass
class ClassBase(Basetype):
    classname: str  # 'box', 'circle', 'arrow', ...


@dataclass
class ShapeBase(Basetype):
    """``shape preset-name`` (ext, docs/spec.md SS3.4): a PowerPoint preset
    geometry by name, e.g. ``shape roundRect``, instead of one of the 14
    fixed classes. Behaves like `box` otherwise; see
    pikslide.pik.layout.PRESET_NAMES for the recognized names."""

    preset: str


@dataclass
class ImageBase(Basetype):
    """``image STRING`` (ext, docs/spec.md SS3.5): a picture, from a path
    relative to the source file. `path` is the raw string as written;
    resolving it against the source file's directory (and checking it
    doesn't escape it) happens in the layout stage, not here."""

    path: str


@dataclass
class TextBase(Basetype):
    text: str
    flags: list[str]
    color: Expr | None = None
    href: str | None = None
    mark: ListMark | None = None


@dataclass
class BlockBase(Basetype):
    """A ``[ ... ]`` grouping -- this is where the tree branches."""

    statements: list[Statement] = field(default_factory=list)


@dataclass
class ObjectStatement(Statement):
    label: str | None
    base: Basetype
    attributes: list[Attribute] = field(default_factory=list)


@dataclass
class LabelPosition(Statement):
    """``PLACENAME: position`` -- names a bare point in space."""

    label: str
    position: Position


@dataclass
class DirectionStatement(Statement):
    direction: str  # 'up', 'down', 'left', 'right'


@dataclass
class AssignStatement(Statement):
    name: str
    op: str  # '=', '+=', '-=', '*=', '/='
    value: Expr


@dataclass
class MacroDefinition:
    name: str
    body: str


@dataclass
class Document:
    """The root of the tree: a statement list plus any macros seen."""

    statements: list[Statement] = field(default_factory=list)
    macros: list[MacroDefinition] = field(default_factory=list)
    base_dir: str = field(default=".", repr=False)
    """The source file's own directory, as parse() was given it: an
    `image` object's path resolves against it too (docs/spec.md SS3.5).
    Not part of the tree, so dump() leaves it out."""
