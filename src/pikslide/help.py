"""`pikslide --help TOPIC`: the intro, lists and a short help for every
keyword, for people and for LLMs driving pikslide.

TOPIC is a page (`intro`, `template`, `llm`), a list (`keywords`,
`classes`, `attributes`, `flags`, `colors`, `shapes`, `variables`,
`prelude`), or any keyword, built-in variable, color or preset shape
(`box`, `chop`, `fill`, `boxwid`, `cyan`, `callout1`, ...). Lists are built
from the source itself -- the lexer's keyword table, the prelude, the preset
shape names -- so they can't go stale; the keyword entries and the shape
descriptions below are written by hand, and tests check that every reserved
word and every preset shape has one.

Printed to a terminal, the text is formatted (bold headings, color
swatches) and long output goes through $PAGER; piped, it is plain text.
The manuals, docs/grammar.md and docs/spec.md, aren't help topics: they're
for reading in the repository.
"""

from __future__ import annotations

import difflib
import functools
import os
import re
import shutil
import subprocess
import sys
from dataclasses import dataclass
from importlib import resources
from importlib.metadata import version

from .pik.layout import PRESET_NAMES, TIP_CALLOUTS, shape_handles
from .pik.preset_text_rects import ADJUST_VALUES
from .pik.tokens import CLASS_NAMES, KEYWORDS

# ---------------------------------------------------------------------------
# Keyword entries
# ---------------------------------------------------------------------------

# What `link` and `href` link to (issue #91).
_LINK_TARGETS = (
    "TARGET is a URL (https://..., mailto:...), a file by its path from the deck, a slide-show jump "
    "(#next, #previous, #first, #last), or a slide of the deck by its number (#3): the deck pikslide "
    "writes has one slide, so a link to another is left out of it, a warning."
)


@dataclass(frozen=True)
class Entry:
    names: tuple[str, ...]
    """The words this entry answers to; the first is its heading."""
    summary: str
    """One line, for the `keywords`/`classes`/`attributes` lists."""
    synopsis: tuple[str, ...] = ()
    body: str = ""
    sections: tuple[tuple[str, str], ...] = ()
    """Further (HEADING, text) sections, e.g. a class's ATTRIBUTES."""
    example: str = ""
    see: tuple[str, ...] = ()
    group: str = "keyword"
    """"class", "attribute", "flag" or "keyword": which list it's in."""
    defaults: tuple[str, ...] = ()
    """Prelude variables whose values the entry shows (DEFAULTS)."""


_CLOSED_ATTRIBUTES = """\
text     "string" [flag ...] ...  ljust  rjust
         (lines of text, among the rest: --help flags)
size     width W (wid)  height H (ht)  radius R (rad)  fit
style    fill C  stroke [C] [thickness T] [thick] [thin] [dashed [L]]
         [dotted [L]] [solid] [invis]
place    at P  with .EDGE at P  same [as X]  behind X
edges    .n .ne .e .se .s .sw .w .nw .c  (.top .bottom .left .right .center)"""

_LINE_ATTRIBUTES = """\
text     "string" [flag ...] ...  ljust  rjust  aligned
         (labels, among the rest: --help flags)
path     [N]  up|down|left|right [N]  go N heading A  from P  to P  then
         right until even with P  close  chop
heads    ->  <-  <->  start|end KIND [small|large] (--help arrowheads)
style    stroke [C] [thickness T] [thick] [thin] [dashed [L]] [dotted [L]]
         [solid] [invis]  fill C (a closed path)
place    same [as X]  behind X
points   .start  .end  Nth vertex of X"""


def _closed(names, summary, body, defaults, example, see=()) -> Entry:
    return Entry(
        names=names,
        summary=summary,
        synopsis=(f"[Label:] {names[0]} [attribute ...]",),
        body=body,
        sections=(("ATTRIBUTES", _CLOSED_ATTRIBUTES),),
        example=example,
        see=("classes", "attributes", "flags", "colors", *see),
        group="class",
        defaults=defaults,
    )


def _line(names, summary, body, defaults, example, see=()) -> Entry:
    return Entry(
        names=names,
        summary=summary,
        synopsis=(f"[Label:] {names[0]} [attribute ...]",),
        body=body,
        sections=(("ATTRIBUTES", _LINE_ATTRIBUTES),),
        example=example,
        see=("classes", "attributes", "chop", *see),
        group="class",
        defaults=defaults,
    )


ENTRIES: tuple[Entry, ...] = (
    # --- object classes --------------------------------------------------
    _closed(("box",), "a rectangle, square or rounded",
            "A rectangle. `radius` rounds its corners.",
            ("boxwid", "boxht", "boxrad"), 'Web: box "Web server" fill accent1 fit'),
    _closed(("circle",), "a circle",
            "A circle: width, height, radius and diameter D all keep it round.",
            ("circlerad",), 'circle "A" radius 0.3'),
    _closed(("ellipse",), "an ellipse", "An ellipse.",
            ("ellipsewid", "ellipseht"), 'ellipse "Start" fit'),
    _closed(("oval",), "a pill shape: a box with round ends",
            "A box whose ends are half circles: its corner radius is half its shorter side, so `radius` "
            "is an error on it.",
            ("ovalwid", "ovalht"), 'oval "Login"'),
    _closed(("diamond",), "a diamond, for a decision", "A diamond (a square on its point).",
            ("diamondwid", "diamondht"), 'diamond "ok?" fit'),
    _closed(("cylinder",), "a cylinder, for a database", "A cylinder; `radius` is the depth of its ends.",
            ("cylwid", "cylht", "cylrad"), 'cylinder "DB"'),
    _closed(("file",), "a page with a folded corner, for a document",
            "A page with its top-right corner folded down; `radius` is the fold's size.",
            ("filewid", "fileht", "filerad"), 'file "report.md"'),
    _closed(("dot",), "a small filled circle",
            "A small filled circle, e.g. to mark a point: width, height, radius and diameter all keep it "
            "round, and its edges are on its outline, as a circle's are (pikchr's are all its center). "
            "To mark a point, put the dot at it: `dot at last line.end`.",
            ("dotrad",), "dot at A.e"),
    _closed(("text",), "text alone, with no outline",
            "Text with no fill and no outline, sized by its strings. A statement that "
            'starts with a string is a text object too: `"hello" at (1, 1)`.',
            ("textwid", "textht"), 'text "Title" bold large at (2, 3)', see=("flags",)),
    Entry(("shape",), "any PowerPoint preset shape, by name",
          synopsis=("[Label:] shape PRESET [attribute ...]",),
          body="One of PowerPoint's ~180 preset geometries (chevron, roundRect, "
               "wedgeRectCallout, ...), matched case-insensitively. It behaves like a box "
               "(default size, attributes, edges of its bounding rectangle). Its text "
               "goes in the preset's own text area, often less than the box (a diamond's "
               "middle half), and `fit` and the overflow warning follow it. `--help shapes` lists "
               "them all; `--help NAME` describes one and its handles.",
          sections=(("ATTRIBUTES", _CLOSED_ATTRIBUTES),),
          example='shape chevron "Step 1" fit',
          see=("shapes", "box", "adjust"), group="class", defaults=("boxwid", "boxht")),
    Entry(("image",), "a picture from a PNG, JPEG, GIF or SVG file",
          synopsis=('[Label:] image "PATH" [attribute ...]',),
          body="A picture; PATH is relative to the source file. Give width or height and "
               "the other follows the aspect ratio; give neither, and it fits in "
               "boxwid × boxht. An SVG needs rsvg-convert on PATH for its PNG fallback.",
          sections=(("ATTRIBUTES", "size     width W  height H\n"
                                   "text     alt \"description\"  \"caption\" ...\n"
                                   "place    at P  with .EDGE at P  behind X"),),
          example='image "icons/db.svg" height 0.4 alt "Database"',
          see=("alt",), group="class", defaults=("boxwid", "boxht")),
    Entry(("block", "[", "]"), "a group of objects with its own names: [ ... ]",
          synopsis=("[Label:] [ statement ... ] [attribute ...]",),
          body="A block: the statements inside are laid out on their own and the block is "
               "placed as one object, the size of their bounding box. Names inside are "
               "reached through the block's label (Outer.Inner). It draws nothing itself.",
          example="Row: [ A: box \"a\"; B: box \"b\" ] at (1, 1)\narrow from Row.B.e right",
          see=("classes",), group="class"),
    _line(("line",), "a straight line or polyline",
          "A line, from the previous object's exit in the current direction unless its "
          "path says otherwise. Its strings go at the middle of the box round it: on a "
          "straight line, on it, but on a bent one, on none of its segments. So a labeled "
          "line that bends is drawn in two: a labeled `line` along one straight piece, then "
          "an `arrow` on from where it ends.", ("linewid", "lineht"),
          'line "no" above from A.e right 0.5\narrow up until even with B then to B.w'),
    _line(("arrow",), "a line with an arrowhead at its end",
          "A line with an arrowhead at its end (`->`); `<-` or `<->` change the heads, "
          "`start` and `end` their kinds.",
          ("linewid", "lineht", "arrowht", "arrowwid"), 'arrow "request" above from A to B chop'),
    _line(("spline",), "a smooth curve through its points",
          "A smooth curve through each point of its path, as PowerPoint's Curve draws "
          "one: a person can move each point (Edit Points). Two points draw a straight line.",
          ("linewid", "lineht"), "spline right then up then right"),
    _line(("arc",), "a quarter circle arc",
          "Turns left, or right with `cw`; the next object goes the way it turned.",
          ("arcrad",), "arc cw from A.n to B.w ->", see=("cw",)),
    _line(("move",), "moves the current point, drawing nothing",
          "Like a line, but invisible: it moves where the next object goes.",
          ("movewid", "lineht"), "move right 0.5"),

    # --- size, style ------------------------------------------------------
    Entry(("width", "wid"), "an object's width", synopsis=("width EXPR[%]",),
          body="Sets the width, in inches; `N%` is a percentage of the current width.",
          example="box width 1.5", group="attribute"),
    Entry(("height", "ht"), "an object's height", synopsis=("height EXPR[%]",),
          body="Sets the height, in inches; `N%` is a percentage of the current height.",
          example="box height 0.3", group="attribute"),
    Entry(("radius", "rad"), "corner radius, or a circle's or arc's radius",
          synopsis=("radius EXPR[%]",),
          body="A circle's or arc's radius; a box's (or file's) corner radius; a "
               "cylinder's end depth.", example="box rad 0.1", group="attribute"),
    Entry(("diameter",), "a circle's diameter", synopsis=("diameter EXPR[%]",),
          example="circle diameter 0.4", group="attribute"),
    Entry(("stroke",), "the line or outline: its color, thickness and dashes",
          synopsis=("stroke [COLOR] [STROKE-ATTRIBUTE ...]", "stroke = COLOR"),
          body="Groups what the object's line or outline looks like: a color first, if "
               "any, then thickness, thick, thin, dashed, dotted, solid or invis. Those "
               "are written only after `stroke`. An error on an object that draws no "
               "line (text, image, move, a block). Assigned as a variable, it sets the "
               "default line color for later objects.",
          example='box "a" stroke accent2 thick dashed', group="attribute",
          sections=(("COLORS", "{colors}"),), see=("colors", "color", "fill"),
          defaults=("stroke",)),
    Entry(("thickness",), "line thickness; as a variable, the default",
          synopsis=("stroke thickness EXPR[%]", "thickness = EXPR"),
          body="The stroke width, in inches (a stroke attribute). Assigned as a variable, "
               "it sets the default for later objects.", example="box stroke thickness 0.03",
          group="attribute", defaults=("thickness",), see=("stroke",)),
    Entry(("thick",), "1.5 times thicker", group="attribute", example="arrow stroke thick", see=("stroke",)),
    Entry(("thin",), "0.67 times as thick", group="attribute", example="line stroke thin", see=("stroke",)),
    Entry(("solid",), "solid, default-thickness stroke (undoes dashed/dotted)", group="attribute",
          synopsis=("stroke solid",), see=("stroke",)),
    Entry(("invis", "invisible"), "no outline", group="attribute",
          body="Hides the line or outline (text still shows).", example='box "label only" stroke invis',
          see=("stroke",)),
    Entry(("dashed",), "a dashed stroke", synopsis=("stroke dashed [EXPR]",),
          body="Dashes of the given length (default `dashwid`).", example="line stroke dashed",
          group="attribute", defaults=("dashwid",), see=("stroke",)),
    Entry(("dotted",), "a dotted stroke", synopsis=("stroke dotted [EXPR]",),
          body="Dots spaced by the given length (default `dashwid`).", group="attribute",
          defaults=("dashwid",), see=("stroke",)),
    Entry(("fill",), "the fill color; as a variable, the default",
          synopsis=("fill COLOR", "fill = COLOR"),
          body="Fills the object's interior: on a line, only a closed one (`close`), and "
               "on one that isn't, it's an error. Assigned as a variable, it sets the default "
               "for later objects, closed lines too.", example="box fill accent1 lighter 60%",
          sections=(("COLORS", "{colors}"),), see=("colors", "theme"), group="attribute",
          defaults=("fill",)),
    Entry(("color",), "a string's color; as a variable, the default text color",
          synopsis=('"string" color COLOR', "color = COLOR"),
          body="A string attribute: colors the string right before it, and no other. "
               "Assigned as a variable, it sets the default text color for later objects. "
               "The line or outline is colored by `stroke`.",
          example='box "alert" color accent2 "details"',
          sections=(("COLORS", "{colors}"),), see=("colors", "theme", "stroke", "fill"), group="flag",
          defaults=("color",)),
    Entry(("href",), "makes a string a hyperlink", synopsis=('"string" href "TARGET"',),
          body="A string attribute: the string right before it links to TARGET, drawn as PowerPoint "
               "draws a hyperlink, underlined, in the theme's hyperlink color (hlink), or in its own "
               "`color` if it has one. " + _LINK_TARGETS + " For the whole object, `link`.",
          example='box "Order API" "see the spec" href "https://example.com/spec" small',
          group="flag", see=("link", "color")),
    Entry(("theme",), "a theme color by slot name", synopsis=('theme "SLOT"',),
          body="A color from the deck's theme, kept linked to it: the diagram recolors "
               "with the template. SLOT is an OOXML scheme color (accent1-6, tx1, tx2, "
               "bg1, bg2, hlink, folHlink, ...); the usual ones are also variables "
               "(accent1, text1, ...).", example='box fill theme "accent3"',
          see=("colors", "lighter")),
    Entry(("lighter", "darker"), "a lighter or darker tint of a color",
          synopsis=("COLOR lighter N%", "COLOR darker N%"),
          body="A tint (lighter) or shade (darker) of a color, as PowerPoint's own "
               "theme color variants.", example="box fill accent1 lighter 60%", see=("colors",)),
    Entry(("none", "off"), "no color", synopsis=("fill none", "stroke off"),
          body="The no-color value: no fill, or no stroke.", see=("colors",)),

    # --- text -------------------------------------------------------------
    Entry(("above", "below"), "text above or below the object's center, or a line",
          synopsis=('"string" above', '"string" below', "N above POSITION"),
          body="As a string attribute: puts the string above (below) the object's center or the "
               "line, stacking with the others there. In a position: that far above "
               "(below) a point.", example='arrow "request" above "reply" below',
          group="flag", see=("flags",)),
    Entry(("ljust", "rjust"), "line the object's strings up on the left or right",
          synopsis=('CLASS "string" ... ljust', 'CLASS "string" ... rjust'),
          body="An object attribute, for all its strings at once: they line up on their "
               "left (right) edges, margin in from the left (right) side of a box or other "
               "closed shape, or from the left (right) end of a line. On a text, `at P` "
               "puts its left (right) edge at P. Not both on one object.",
          example='box "one" "three" ljust width 2', group="attribute", see=("flags", "margin")),
    Entry(("center",), "centered text; the center edge point", synopsis=('"string" center', "X.center"),
          body="As a string attribute: centered, on the center line. As an edge: the object's "
               "center (also `.c`).", group="flag", see=("flags", "edges")),
    Entry(("bold", "italic"), "bold or italic text", synopsis=('"string" bold', '"string" italic'),
          group="flag", example='box "Title" bold "subtitle" italic', see=("flags",)),
    Entry(("mono", "monospace"), "reserved, not supported: an error (there's no monospace text)"),
    Entry(("aligned",), "turns a straight line's labels to its direction",
          synopsis=('LINE "string" ... aligned',),
          body="A line's attribute, for all its labels at once: each turns to the line's direction, never "
               "upside down, `above` and `below` putting it on either side of the line, `ljust` and `rjust` "
               "from the line's ends along it. Only on a line, an arrow or a move of one segment.",
          example='arrow "request" above from A.ne to B.w aligned', group="attribute", see=("ljust", "above")),
    Entry(("small", "medium", "large", "big"), "text size; as variables, the three sizes",
          synopsis=('"string" small', '"string" large', "small = 9pt"),
          body="Text flags for the three sizes (`big` is `large`); the last one on a "
               "string wins. Assigned as variables, they set the sizes, in points.",
          example='box "Title" large "detail" small', group="flag",
          defaults=("small", "medium", "large"), see=("flags",)),
    Entry(("major",), "text in the theme's heading font", group="flag", see=("flags", "typeface")),

    # --- placement and paths ---------------------------------------------
    Entry(("at",), "where the object's center goes", synopsis=("at POSITION",),
          example="box at (1, 2)", group="attribute", see=("with",)),
    Entry(("with",), "which point of the object goes at a position",
          synopsis=("with .EDGE at POSITION",), example="box with .nw at A.se",
          group="attribute", see=("edges", "at")),
    Entry(("from", "to"), "a line's start and end points", synopsis=("from POSITION", "to POSITION"),
          body="Where a line starts and (another segment) ends. Naming an object "
               "(`to B`) means its center; with `chop`, its edge facing the line.",
          example="arrow from A.e to B.w", group="attribute", see=("chop", "then")),
    Entry(("then",), "starts a new segment of a line's path",
          synopsis=("then", "then [N] heading A", "then [N] EDGE"),
          example="line right then down then right", group="attribute"),
    Entry(("go",), "moves the path", synopsis=("go DIRECTION [N]", "go N heading A", "go N EDGE"),
          example="line go up 0.5 then go right", group="attribute"),
    Entry(("heading",), "a compass angle, in degrees (0 is up)",
          synopsis=("go N heading A", "N heading A from POSITION"),
          example="arrow go 1 heading 45", group="attribute"),
    Entry(("up", "down", "left", "right"), "a direction: of chaining, or of a line's path",
          synopsis=("up", "right [N]", "right until even with POSITION", "N left of POSITION"),
          body="A statement on its own changes the current direction, in which objects "
               "chain edge to edge. On a line, it moves the path that way. In a position, "
               "`N left of P` is N inches to the left of P.",
          example="down\nbox; box\narrow right 0.5", group="attribute"),
    Entry(("until", "even"), "a move that stops level with a point",
          synopsis=("DIRECTION until even with POSITION", "DIRECTION even with POSITION"),
          example="line down until even with B then right", group="attribute"),
    Entry(("close",), "closes a line's path back to its start", group="attribute",
          example="line right then up then left close"),
    Entry(("chop",), "trims a line's ends to the edges of the objects it joins",
          body="Ends a line at the object named by its `from`/`to`, not at its center: "
               "where it crosses a circle's or an ellipse's outline; on any other object, a "
               "box, an oval, a diamond or a preset shape too, at the compass point facing "
               "it (.n .ne .e ...), which may be off its outline. To end on such an "
               "outline, `attach` the line.",
          example="arrow from A to B chop", group="attribute", see=("attach",)),
    Entry(("attach", "path"), "attaches a line's ends to the objects they're on",
          synopsis=("attach [path straight|elbow|curved]",),
          body="Writes the line as a connector whose ends follow the objects they're on "
               "when moved. An end attaches at a site (a box's .n .e .s .w, a "
               "circle's 8 compass points) of the object its from/to names, else of the one "
               "there; one that can't is a warning. `path elbow` routes it at right angles, "
               "as PowerPoint does; `path curved` curves along that route.",
          example="arrow from A.e to B.n attach path elbow", group="attribute"),
    Entry(("arrowheads",), "the kind and size of the arrowhead at a line's start or end",
          synopsis=("start|end triangle|open|stealth|diamond|oval|none [small|large]",),
          body="Sets the head at that end, whatever ->, <- or <-> say. open is a V; "
               "diamond and oval are centered on the end. Each grows with the line's "
               "thickness; small and large shrink or enlarge it.",
          example="line from A to B start diamond end open large", group="attribute",
          see=("arrow",)),
    Entry(("cw", "ccw"), "an arc's direction: clockwise or counterclockwise",
          group="attribute", example="arc cw"),
    Entry(("vertical",), "sets an object's text vertically (縦書き)",
          body="Each string a column, the first on the right; East Asian characters upright, others turned.",
          example='box "店頭" vertical fit', group="attribute"),
    Entry(("group",), "writes a block as one PowerPoint group",
          body="Its objects then move together in PowerPoint.",
          example='[ G: diamond; text "?" at G ] group', group="attribute"),
    Entry(("same",), "copies size and style from another object",
          synopsis=("same", "same as OBJECT"),
          body="Copies size and style from the previous object of the same class, or "
               "from the one named.", example="box same as Web", group="attribute"),
    Entry(("fit",), "sizes the object to its text",
          body="Makes the object just big enough for its text, in the deck's fonts, plus margin "
               "at the sides and vmargin above and below. A shape whose text area is less than "
               "its box (a circle, a diamond, flowChartInputOutput's slanted ends) is made bigger "
               "to match.",
          example='box "a longer label" fit', group="attribute", see=("margin", "vmargin")),
    Entry(("behind",), "draws the object just below another in z-order",
          synopsis=("behind OBJECT",), example="box fill bg2 behind Web", group="attribute"),
    Entry(("alt",), "an image's accessibility description", synopsis=('alt "TEXT"',),
          group="attribute", see=("image",)),
    Entry(("link",), "makes the object a link, clicked in a slide show", synopsis=('link "TARGET"',),
          body="An object attribute: the object links to TARGET in a slide show, and looks no different. On "
               "a line, its labels link too; on a block, each object in it without a link of its own. An "
               "error on a move, and on a text with no strings, which draw nothing. " + _LINK_TARGETS
               + " For one string, `href`.",
          example='Docs: box "Docs" link "https://example.com/docs"\nbox "Next" link "#next"',
          group="attribute", see=("href",)),
    Entry(("adjust", "tip"), "set a preset shape's handles, or point a callout",
          synopsis=("adjust NAME L[%]", "adjust adjN V", "tip at POSITION"),
          body="shaft.width, head.length (block arrows, homePlate, chevron): a length or a % of "
               "their side. Or the preset's own names (adj1, ...): 100000 for 1. `tip` points a "
               "callout. `--help NAME` lists a preset's handles.",
          example='shape rightArrow "Next" adjust head.length 0.15\n'
                  'shape wedgeRectCallout "Slow" tip at B.ne',
          group="attribute", see=("shape", "rad")),
    Entry(("rotate", "flipH", "flipV"), "turn or mirror a preset shape",
          synopsis=("rotate DEG", "flipH", "flipV"),
          body="Clockwise about its center, or mirrored in its box, as in PowerPoint. wid and ht "
               "size it unturned; its edges and A.wid, A.ht are as drawn.",
          example="shape triangle wid 0.3 ht 0.22 rotate -90", group="attribute", see=("shape",)),

    # --- positions and references ------------------------------------------
    Entry(("edges", "n", "north", "ne", "e", "east", "se", "s", "south", "sw", "w", "west", "nw",
           "c", "t", "top", "bot", "bottom", "start", "end"),
          "points on an object: .n .ne .e ... .c, start/end of a line",
          synopsis=("OBJECT.EDGE", "EDGE of OBJECT"),
          body="Compass points of an object's bounding box: n, ne, e, se, s, sw, w, nw "
               "(north, east, ... ; top = t = n, bottom = bot = s), and c (center). A "
               "line also has start and end. n ... nw, north ... west, c, t and bot are points "
               "only after a dot, before `of`, after `with` and after a go or then amount; "
               "elsewhere they are ordinary names: `w = 0.5`, then `A.w + (w, 0)`.",
          example="arrow from A.e to B.nw",
          see=("with", "vertex")),
    Entry(("of", "the", "way", "between", "and"), "positions between two points",
          synopsis=("F of the way between P and Q", "F between P and Q", "F <P, Q>",
                    "EDGE of OBJECT"),
          body="A point a fraction F of the way from P to Q (0.5 is the middle).",
          example="dot at 1/3 of the way between A and B"),
    Entry(("first", "last", "previous", "nth"), "objects by order: 2nd box, last arrow",
          synopsis=("Nth [last] CLASS", "last [CLASS]", "previous"),
          body="The Nth (1st, 2nd, 3rd, ...; first) object of a class, counting from the "
               "start, or from the end with last. `previous` is the object just before.",
          example="arrow from 1st box to last box", see=("this", "in")),
    Entry(("in",), "narrows a reference to a block", synopsis=("Nth CLASS in BLOCK",),
          example="arrow from 2nd box in Row to Web"),
    Entry(("this",), "the object being defined", example="box with .w at this.e"),
    Entry(("vertex",), "a point of a line's path", synopsis=("Nth vertex of OBJECT",),
          example="dot at 2nd vertex of last line"),
    Entry(("x", "y"), "a point's coordinates", synopsis=("POSITION.x", "POSITION.y"),
          body="Coordinates only after a dot; elsewhere x and y are ordinary names: `x = A.x`.",
          example="box at (A.x, B.y)"),
    Entry(("dist",), "the distance between two points", synopsis=("dist(P, Q)",),
          example="line right dist(A, B)"),
    Entry(("functions", "abs", "cos", "sin", "sqrt", "int", "min", "max", "atan2"), "math functions",
          synopsis=("abs(X)", "cos(X)", "sin(X)", "sqrt(X)", "int(X)", "min(X, Y)", "max(X, Y)",
                    "atan2(Y, X)"),
          body="cos and sin take degrees, and atan2 gives them: the angle from (0, 0) to (X, Y), "
               "-180 to 180, counterclockwise from the right. A line's own is "
               "atan2(B.y - A.y, B.x - A.x).",
          example="shape triangle wid 0.2 ht 0.2 at B rotate 90 - atan2(B.y - A.y, B.x - A.x)"),

    # --- statements -----------------------------------------------------
    Entry(("define",), "defines a macro", synopsis=("define NAME { BODY }", "NAME(ARG, ...)"),
          body="Defines a macro; `$1` ... `$9` in BODY are its arguments. The name must "
               "start with a lowercase letter and not already be a variable. An argument or "
               "a body that is an expression is one value, as if in parentheses: `5 - $1` "
               "with `1 + 1` is 3. Anything else, such as attributes, is pasted in as text. "
               "A macro that labels objects writes them in a block, so that its names stay "
               "in it: `P: pair` labels the block, and `P.A` is its `A`.",
          example='define card { box $1 fill accent1 fit }\ncard("Web")\n'
                  'define pair { [ A: box "a"; B: box "b" ] }\nP: pair\narrow from P.B.e right'),
    Entry(("include",), "reads definitions from another file", synopsis=('include "PATH"',),
          body="Reads variables and macros from PATH (relative to the file, or a "
               "--include-path directory, or else one pikslide ships: figures.pik, dfd.pik). An included "
               "file can't draw anything.",
          example='include "house.pik"', see=("figures", "dfd")),
    Entry(("as",), "names the object `same` copies", synopsis=("same as OBJECT",), see=("same",)),
)


# ---------------------------------------------------------------------------
# The prelude: built-in variables and color names
# ---------------------------------------------------------------------------

_VARIABLE_DOCS = {
    "arcrad": "default arc radius",
    "arrowht": "arrowhead length",
    "arrowwid": "arrowhead width",
    "boxht": "default box height",
    "boxrad": "default box corner radius",
    "boxwid": "default box width",
    "charht": "text line height, when no real font is measured",
    "charwid": "character width, when no real font is measured",
    "circlerad": "default circle radius",
    "color": "default text color",
    "cylht": "default cylinder height",
    "cylrad": "default depth of a cylinder's ends",
    "cylwid": "default cylinder width",
    "dashwid": "default dash length of dashed/dotted",
    "diamondht": "default diamond height",
    "diamondwid": "default diamond width",
    "dotrad": "dot radius",
    "ellipseht": "default ellipse height",
    "ellipsewid": "default ellipse width",
    "fileht": "default file height",
    "filerad": "default size of a file's folded corner",
    "filewid": "default file width",
    "fill": "default fill color",
    "lineht": "default length of a vertical line",
    "linewid": "default length of a horizontal line",
    "margin": "space between text and an object's sides, or a line's ends; a --template may set it",
    "movewid": "default length of a move",
    "ovalht": "default oval height",
    "ovalwid": "default oval width",
    "stroke": "default line and outline color",
    "textht": "default height of a text object with no strings",
    "textwid": "default width of a text object with no strings",
    "thickness": "default line thickness",
    "vmargin": "space between text and an object's top and bottom; a --template may set it",
    "small": "the small text size",
    "medium": "the medium (default) text size",
    "large": "the large text size",
    "typeface": 'font family for all text; "" means the theme\'s',
    "lang": 'language of East Asian text with no kana or Hangul ("zh-CN", "zh-TW", "ko-KR"); '
            "picks the theme's East Asian font",
    "layout": 'the --template slide layout, by name or id ("": Title and Content); '
              "settings file only",
    "primary": "a house color, for a template's settings file to repoint",
    "emphasis": "a house accent color, for a template's settings file to repoint",
}


def prelude_text() -> str:
    return resources.files("pikslide").joinpath("prelude.pik").read_text(encoding="utf-8")


def prelude_values() -> dict[str, str]:
    """Each prelude assignment's value, as written (`0.75`, `9pt`,
    `0xf0f8ff`, `theme "accent1"`, `text2`)."""
    values = {}
    for line in prelude_text().splitlines():
        m = re.match(r"\s*([A-Za-z_]\w*)\s*=\s*(.*?)\s*$", line)
        if m:
            values[m.group(1)] = m.group(2)
    return values


# ---------------------------------------------------------------------------
# The macros pikslide bundles: includes/figures.pik (issue #38), for
# diagrams whose shape is the point, and includes/dfd.pik (issue #74), for
# a data flow diagram's parts
# ---------------------------------------------------------------------------


def include_text(name: str) -> str:
    """A file pikslide ships for `include`, such as figures.pik."""
    return resources.files("pikslide").joinpath("includes", name).read_text(encoding="utf-8")


@functools.cache
def _include_entries(name: str, topic: str) -> tuple[Entry, ...]:
    """Each entry in the bundled file `name`, from its `#:` comment: its
    names and summary (`cycle3 cycle4 | ...`), its synopsis, its
    description, and after EXAMPLE, its example. `topic` lists them."""
    entries, block = [], []
    for line in include_text(name).splitlines() + [""]:
        if line.startswith("#:"):
            block.append(line[3:])
            continue
        if block:
            names, summary = block[0].split(" | ")
            cut = block.index("EXAMPLE")
            entries.append(Entry(
                names=tuple(names.split()), summary=summary, synopsis=(block[1],), body=" ".join(block[2:cut]),
                example="\n".join(block[cut + 1:]), see=(topic, "include", "define"), group=topic))
            block = []
    return tuple(entries)


def figure_entries() -> tuple[Entry, ...]:
    """The figures' families (scripts/gen_figures.py writes their comments)."""
    return _include_entries("figures.pik", "figures")


def dfd_entries() -> tuple[Entry, ...]:
    """A data flow diagram's parts, a macro each."""
    return _include_entries("dfd.pik", "dfd")


def _macro_entries() -> dict[str, Entry]:
    """Every bundled macro's entry, by its name."""
    return {name: e for e in (*figure_entries(), *dfd_entries()) for name in e.names}


def _include_sizes(name: str) -> dict[str, str]:
    """The variables the bundled file `name` assigns: the sizes it draws at."""
    return dict(re.findall(r"(?m)^(\w+) = (\S+)$", include_text(name)))


def _figure_names(entry: Entry) -> str:
    return entry.names[0] if len(entry.names) == 1 else f"{entry.names[0]}..{entry.names[-1]}"


def _figure_list(style: _Style) -> str:
    sizes = _include_sizes("figures.pik")
    note = (f'Macros for diagrams whose shape is the point, in a file pikslide ships: include "figures.pik" '
            f"first. Each draws a block whose parts are named in it (P.S1, P.C); each argument is a part's "
            f"strings and attributes, written last, so that they win (\"Check\" fill emphasis). figwid and "
            f"fight ({sizes['figwid']} and {sizes['fight']}) are the size a figure fits in: assign them after the "
            f"include to change it. pikslide --help NAME describes one.")
    rows = [(_figure_names(e), e.summary) for e in figure_entries()]
    return _format_list('Figures  (include "figures.pik")', rows, style) + "\n" + _wrap(note, style.width, 2) + "\n"


def _dfd_list(style: _Style) -> str:
    sizes = ", ".join(f"{n} {v}" for n, v in _include_sizes("dfd.pik").items())
    note = ('Macros for a data flow diagram\'s parts, in a file pikslide ships: include "dfd.pik" first, then '
            "draw the flows as arrows, each labeled with the data it carries. Each argument is a piece's strings "
            "and attributes, written last, so that they win. A part that is a block names its pieces (P.Name) "
            "and is a group; its edges are where a flow meets it. The sizes, in inches, to assign after the "
            f"include to change them: {sizes}. pikslide --help NAME describes one.")
    rows = [(e.names[0], e.summary) for e in dfd_entries()]
    return (_format_list('Data flow diagrams  (include "dfd.pik")', rows, style) + "\n"
            + _wrap(note, style.width, 2) + "\n")


# ---------------------------------------------------------------------------
# Recipes: a whole diagram of each kind, its notes in comments (recipes/,
# issue #75)
# ---------------------------------------------------------------------------

RECIPES = {
    "flowchart": "a program's steps, decisions and loops: quicksort",
    "architecture": "a system's parts and what each talks to: a Django web system",
    "dfd": "a data flow diagram, with dfd.pik's macros: order handling, DeMarco/Yourdon and Gane-Sarson",
}
RECIPE_FILES = {"dfd": ("dfd-demarco-yourdon", "dfd-gane-sarson")}
"""A recipe's files, in recipes/, where it isn't one by its own name. None
is named after a file pikslide ships for `include`, such as dfd.pik: a
recipe beside it that includes that would read it instead."""


def recipe_text(name: str) -> str:
    """The recipe file `name`: a .pik to copy and adapt, its notes in comments."""
    return resources.files("pikslide").joinpath("recipes", f"{name}.pik").read_text(encoding="utf-8")


def _recipe_list(style: _Style) -> str:
    note = ("Each is a whole diagram of its kind, to copy and adapt, its notes in comments: first the symbols "
            "and what draws each, then how it's laid out. Read the one for the kind of diagram you draw "
            "before drawing it.")
    rows = [(name, summary) for name, summary in RECIPES.items()]
    return _format_list("Recipes  (pikslide --help NAME)", rows, style) + "\n" + _wrap(note, style.width, 2) + "\n"


def _css_colors() -> dict[str, int]:
    return {name: int(v, 16) for name, v in prelude_values().items() if re.fullmatch(r"0x[0-9a-fA-F]{6}", v)}


def _theme_colors() -> dict[str, str]:
    return {name: v for name, v in prelude_values().items() if v.startswith("theme ")}


# What each theme slot is for, by the name `theme "SLOT"` takes.
_THEME_SLOT_DOCS = {
    "tx1": "dark 1 color, for text", "bg1": "light 1 color, for backgrounds",
    "tx2": "dark 2 color", "bg2": "light 2 color",
    **{f"accent{i}": f"accent color {i}" for i in range(1, 7)},
    "hlink": "hyperlink color", "folHlink": "followed-hyperlink color",
}


@functools.cache
def _builtin_theme_colors() -> dict[str, int]:
    from .pptx_writer import default_theme_colors  # opens python-pptx's template: only when shown

    return default_theme_colors()


def _color_chain(name: str) -> list[str]:
    """Variable `name`'s value, and on through any variable it names, to a
    color: `primary` gives [`text2`, `theme "tx2"`]. [] if `name` isn't a
    color."""
    values, chain = prelude_values(), []
    while name in values and values[name] not in chain:
        name = values[name]
        chain.append(name)
        if re.fullmatch(r"0x[0-9a-fA-F]{6}", name) or name.startswith("theme "):
            return chain
    return []


# ---------------------------------------------------------------------------
# Preset shapes: what each one looks like
#
# Written by hand from each preset as PowerPoint draws it with its handles
# at their defaults; a test checks the keys are exactly PRESET_NAMES.
# ---------------------------------------------------------------------------

# Above the list (`--help shapes`), and below one shape's description
# (`--help NAME`).
_SHAPES_NOTE = (
    "Each is stretched to the object's box. A callout's leader line or pointer reaches outside "
    "the box; edges and chop still use the box. Action buttons are pictures only: no click "
    "action is attached."
)
_SHAPE_NOTE = (
    "Drawn with PowerPoint's default geometry, unless adjust or tip sets its handles, stretched "
    "to the object's box. Edges and chop use the box, even where the shape reaches outside it."
)

_SHAPE_DOCS = {
    "accentBorderCallout1": "as borderCallout1, with a vertical accent bar between the box and the line",
    "accentBorderCallout2": "as borderCallout2, with a vertical accent bar between the box and the line",
    "accentBorderCallout3": "as borderCallout3, with a vertical accent bar between the box and the line",
    "accentCallout1": "as callout1, with a vertical accent bar between the box and the line",
    "accentCallout2": "as callout2, with a vertical accent bar between the box and the line",
    "accentCallout3": "as callout3, with a vertical accent bar between the box and the line",
    "actionButtonBackPrevious": "a button with a left-pointing triangle (back)",
    "actionButtonBeginning": "a button with a triangle pointing left at a bar (to the start)",
    "actionButtonBlank": "a plain button, no icon",
    "actionButtonDocument": "a button with a page icon",
    "actionButtonEnd": "a button with a triangle pointing right at a bar (to the end)",
    "actionButtonForwardNext": "a button with a right-pointing triangle (next)",
    "actionButtonHelp": "a button with a question mark",
    "actionButtonHome": "a button with a house",
    "actionButtonInformation": 'a button with an "i" in a circle',
    "actionButtonMovie": "a button with a movie camera",
    "actionButtonReturn": "a button with a U-turn arrow",
    "actionButtonSound": "a button with a loudspeaker",
    "arc": "a curved line: the top-right quarter of an ellipse's outline "
           "(a fill shows the quarter pie under it)",
    "bentArrow": "a block arrow rising from the lower left, curving round, pointing right",
    "bentUpArrow": "a block arrow running right along the bottom, turning sharply up",
    "bevel": "a box framed by a sloped rim, like a raised button",
    "blockArc": "a thick arch: the top half of a ring",
    "borderCallout1": "an outlined box with a straight leader line out of its left side, "
                      "ending below and to the left",
    "borderCallout2": "as borderCallout1, but the leader line bends once",
    "borderCallout3": "as borderCallout1, but the leader line bends twice",
    "bracePair": "a pair of curly braces { } on the box's sides (a fill shows between them)",
    "bracketPair": "a pair of round-cornered brackets ( ) on the box's sides (a fill shows between them)",
    "callout1": "a box with no outline (unfilled, only the line shows) and a straight leader "
                "line out of its left side, ending below and to the left",
    "callout2": "as callout1, but the leader line bends once",
    "callout3": "as callout1, but the leader line bends twice",
    "can": "an upright cylinder, as the cylinder class",
    "chartPlus": "a plus (+) of two lines across the box, no outline",
    "chartStar": "an asterisk of three lines across the box: an X and a vertical",
    "chartX": "an X of two lines from corner to corner, no outline",
    "chevron": "a band pointing right, notched on the left: a > arrow",
    "chord": "an ellipse with its upper right sliced off by a straight line",
    "circularArrow": "a thin curved block arrow arching over the top, clockwise",
    "cloud": "a cloud",
    "cloudCallout": "a thought bubble: a cloud with a trail of small circles to the lower left",
    "corner": "an L: a thick right angle",
    "cornerTabs": "small triangles in the four corners, nothing between",
    "cube": "a 3-D box: a front face with the top and right sides showing",
    "curvedDownArrow": "a block arrow arching up from the lower left and down to the right",
    "curvedLeftArrow": "a block arrow looping round on the right, pointing back left",
    "curvedRightArrow": "a block arrow looping round on the left, pointing back right",
    "curvedUpArrow": "a block arrow dipping down in a U, pointing up at the right",
    "decagon": "a 10-sided polygon",
    "diagStripe": "a diagonal band across the upper left, from corner to corner",
    "diamond": "a diamond, as the diamond class",
    "dodecagon": "a 12-sided polygon",
    "donut": "a ring: an ellipse with an elliptical hole",
    "doubleWave": "a flag: a band whose top and bottom edges wave twice",
    "downArrow": "a block arrow pointing down",
    "downArrowCallout": "a box with a block arrow pointing down from its bottom",
    "ellipse": "an ellipse, as the ellipse class",
    "ellipseRibbon": "a banner curving down in the middle: a front panel between folded-back ends",
    "ellipseRibbon2": "a banner arching up in the middle: a front panel between folded-back ends",
    "flowChartAlternateProcess": "flowchart alternate process: a rounded rectangle",
    "flowChartCollate": "flowchart collate: an hourglass of two triangles tip to tip",
    "flowChartConnector": "flowchart connector: an ellipse",
    "flowChartDecision": "flowchart decision: a diamond",
    "flowChartDelay": "flowchart delay: a D, flat on the left and round on the right",
    "flowChartDisplay": "flowchart display: pointed on the left, round on the right",
    "flowChartDocument": "flowchart document: a rectangle with a wavy bottom",
    "flowChartExtract": "flowchart extract: a triangle pointing up",
    "flowChartInputOutput": "flowchart data (input/output): a parallelogram",
    "flowChartInternalStorage": "flowchart internal storage: a rectangle with lines along its top "
                                "and left",
    "flowChartMagneticDisk": "flowchart disk (database): an upright cylinder",
    "flowChartMagneticDrum": "flowchart direct access storage: a cylinder on its side",
    "flowChartMagneticTape": "flowchart tape: a circle with a tail at the lower right",
    "flowChartManualInput": "flowchart manual input: a box whose top slopes up to the right",
    "flowChartManualOperation": "flowchart manual operation: a trapezoid, wide at the top",
    "flowChartMerge": "flowchart merge: a triangle pointing down",
    "flowChartMultidocument": "flowchart documents: a stack of wavy-bottomed pages",
    "flowChartOfflineStorage": "flowchart offline storage: a down triangle with a line across its tip",
    "flowChartOffpageConnector": "flowchart off-page connector: a box pointed at the bottom",
    "flowChartOnlineStorage": "flowchart stored data: round on the left, hollowed on the right",
    "flowChartOr": "flowchart or: an ellipse with a plus (+) inside",
    "flowChartPredefinedProcess": "flowchart predefined process: a box with doubled sides",
    "flowChartPreparation": "flowchart preparation: a hexagon pointed left and right",
    "flowChartProcess": "flowchart process: a rectangle",
    "flowChartPunchedCard": "flowchart card: a box with its top left corner cut off",
    "flowChartPunchedTape": "flowchart punched tape: a band with wavy top and bottom edges",
    "flowChartSort": "flowchart sort: a diamond split by a horizontal line",
    "flowChartSummingJunction": "flowchart summing junction: an ellipse with an X inside",
    "flowChartTerminator": "flowchart terminator: a box with half-round ends",
    "foldedCorner": "a page with its lower right corner folded, as the file class",
    "frame": "a picture frame: a thick border round a rectangular hole",
    "funnel": "a funnel: a cone, point down, under an open rim",
    "gear6": "a gear with 6 teeth",
    "gear9": "a gear with 9 teeth",
    "halfFrame": "the top and left sides of a frame: an upside-down L",
    "heart": "a heart",
    "heptagon": "a 7-sided polygon",
    "hexagon": "a hexagon, pointed left and right",
    "homePlate": "a box pointed on the right, like a process-step arrow",
    "horizontalScroll": "a parchment scroll, unrolled sideways",
    "irregularSeal1": "an explosion: a jagged starburst",
    "irregularSeal2": "an explosion: a jagged starburst, more irregular",
    "leftArrow": "a block arrow pointing left",
    "leftArrowCallout": "a box with a block arrow pointing left from its left side",
    "leftBrace": "a left curly brace { (a fill shows on its open side)",
    "leftBracket": "a left bracket [ with rounded corners (a fill shows on its open side)",
    "leftCircularArrow": "a thin curved block arrow along the bottom, counterclockwise",
    "leftRightArrow": "a block arrow pointing both left and right",
    "leftRightArrowCallout": "a box with block arrows out of its left and right sides",
    "leftRightCircularArrow": "a thin curved block arrow arching over the top, a head at each end",
    "leftRightRibbon": "a ribbon: an arrow pointing left at the top, folding under to point right "
                       "at the bottom",
    "leftRightUpArrow": "a T of block arrows, heads left, right and up",
    "leftUpArrow": "an L of block arrows, heads left and up",
    "lightningBolt": "a lightning bolt",
    "lineInv": "a straight line from the lower left corner to the upper right",
    "mathDivide": "a thick division sign: a bar between two dots",
    "mathEqual": "a thick equals sign (=)",
    "mathMinus": "a thick minus sign (-)",
    "mathMultiply": "a thick multiplication sign (x)",
    "mathNotEqual": "a thick not-equal sign: = struck through",
    "mathPlus": "a thick plus sign (+)",
    "moon": "a crescent moon, its points to the right",
    "noSmoking": 'a "no" sign: a ring with a diagonal bar',
    "nonIsoscelesTrapezoid": "a trapezoid whose sides may slope differently (by default, as trapezoid)",
    "notchedRightArrow": "a block arrow pointing right, with a notch in its tail",
    "octagon": "an octagon: a box with its four corners cut off",
    "parallelogram": "a parallelogram leaning right",
    "pentagon": "a pentagon, point up",
    "pie": "a pie with its upper right quarter cut out",
    "pieWedge": "a quarter disc, its square corner at the lower right",
    "plaque": "a box with scooped-out corners",
    "plaqueTabs": "quarter-circle tabs in the four corners, nothing between",
    "plus": "a thick cross (+) filling the box",
    "quadArrow": "block arrows pointing up, down, left and right",
    "quadArrowCallout": "a box with block arrows out of all four sides",
    "rect": "a rectangle, as the box class",
    "ribbon": "a banner: a front panel set lower than its two folded-back ends",
    "ribbon2": "a banner: a front panel set higher than its two folded-back ends",
    "rightArrow": "a block arrow pointing right",
    "rightArrowCallout": "a box with a block arrow pointing right from its right side",
    "rightBrace": "a right curly brace } (a fill shows on its open side)",
    "rightBracket": "a right bracket ] with rounded corners (a fill shows on its open side)",
    "round1Rect": "a rectangle with its top right corner rounded",
    "round2DiagRect": "a rectangle with its top left and bottom right corners rounded",
    "round2SameRect": "a rectangle with its top two corners rounded",
    "roundRect": "a rounded rectangle, as a box with rad",
    "rtTriangle": "a right triangle, the right angle at the lower left",
    "smileyFace": "a smiley face",
    "snip1Rect": "a rectangle with its top right corner cut off",
    "snip2DiagRect": "a rectangle with its top right and bottom left corners cut off",
    "snip2SameRect": "a rectangle with its top two corners cut off",
    "snipRoundRect": "a rectangle with its top left corner rounded and its top right cut off",
    "squareTabs": "small squares in the four corners, nothing between",
    "star10": "a 10-point star",
    "star12": "a 12-point star",
    "star16": "a 16-point star",
    "star24": "a 24-point star",
    "star32": "a 32-point star",
    "star4": "a 4-point star",
    "star5": "a 5-point star",
    "star6": "a 6-point star",
    "star7": "a 7-point star",
    "star8": "an 8-point star",
    "stripedRightArrow": "a block arrow pointing right, with stripes at its tail",
    "sun": "a sun: an ellipse ringed by triangular rays",
    "swooshArrow": "a sweeping curved arrow, rising to the right",
    "teardrop": "a teardrop: an ellipse with a pointed upper right corner",
    "trapezoid": "a trapezoid, narrow at the top",
    "triangle": "an isosceles triangle, point up",
    "upArrow": "a block arrow pointing up",
    "upArrowCallout": "a box with a block arrow pointing up from its top",
    "upDownArrow": "a block arrow pointing both up and down",
    "upDownArrowCallout": "a box with block arrows out of its top and bottom",
    "uturnArrow": "a U-turn block arrow: up, over the top, and back down",
    "verticalScroll": "a parchment scroll, unrolled downward",
    "wave": "a flag: a band whose top and bottom edges wave once",
    "wedgeEllipseCallout": "a speech bubble: an ellipse with a pointer below, left of center",
    "wedgeRectCallout": "a speech bubble: a rectangle with a pointer below, left of center",
    "wedgeRoundRectCallout": "a speech bubble: a rounded rectangle with a pointer below, left of center",
}


# ---------------------------------------------------------------------------
# Text: formatting, for a terminal or plain
# ---------------------------------------------------------------------------


@dataclass
class _Style:
    tty: bool
    width: int = 80

    def bold(self, s: str) -> str:
        return f"\033[1m{s}\033[0m" if self.tty else s

    def swatch(self, rgb: int) -> str:
        if not self.tty:
            return ""
        r, g, b = rgb >> 16, (rgb >> 8) & 0xFF, rgb & 0xFF
        return f"\033[48;2;{r};{g};{b}m    \033[0m "


def _indent(text: str, n: int = 4) -> str:
    return "\n".join((" " * n + line) if line else "" for line in text.splitlines())


def _wrap(text: str, width: int, n: int = 4) -> str:
    import textwrap

    return "\n".join(textwrap.fill(p, width=width - n, initial_indent=" " * n, subsequent_indent=" " * n)
                     for p in text.split("\n"))


def _theme_color_lines(style: _Style) -> list[str]:
    builtin = _builtin_theme_colors()
    lines = ["Theme colors (follow the deck's theme; RGB as in the built-in Office theme):"]
    for name, value in _theme_colors().items():
        rgb = builtin[value.split('"')[1]]
        lines.append(f"  {style.swatch(rgb)}{name:<10} {value:<18} 0x{rgb:06x}")
    return lines + ["  theme \"SLOT\"  any OOXML scheme color; COLOR lighter N% / darker N% for tints",
                    "  none, off    no color"]


def _color_list(style: _Style) -> str:
    lines = _theme_color_lines(style) + ["", "Named colors (CSS):"]
    for name, rgb in _css_colors().items():
        lines.append(f"  {style.swatch(rgb)}{name:<22} 0x{rgb:06x}")
    return "\n".join(lines)


def _format_entry(entry: Entry, style: _Style) -> str:
    """An entry's page, for a person (`--help llm` has its own: _llm_entry())."""
    values = prelude_values()
    out = [style.bold(" ".join(n.upper() for n in entry.names[:1])) + " — " + entry.summary]
    if len(entry.names) > 1:
        out.append(f"    also: {', '.join(entry.names[1:])}")
    if entry.synopsis:
        out += ["", style.bold("SYNOPSIS"), _indent("\n".join(entry.synopsis))]
    if entry.body:
        body = _INLINE_CODE.sub(lambda m: style.bold(m.group(1)) if style.tty else m.group(0), entry.body)
        out += ["", style.bold("DESCRIPTION"), _wrap(body, style.width)]
    if entry.defaults:
        out += ["", style.bold("DEFAULTS"),
                _indent("\n".join(f"{name} = {values.get(name, '?')}" for name in entry.defaults))]
    for heading, text in entry.sections:
        text = text.replace("{colors}", _color_list(style))
        out += ["", style.bold(heading), _indent(text)]
    if entry.example:
        out += ["", style.bold("EXAMPLE"), _indent(entry.example)]
    if entry.see:
        out += ["", style.bold("SEE ALSO"), _indent(", ".join(f"--help {s}" for s in entry.see))]
    return "\n".join(out) + "\n"


_VARIABLE_NOTE = ("A built-in variable, set by the prelude: assign it to change it from then on, in the\n"
                  "program or in a template's settings file.")


def _format_variable(name: str, style: _Style) -> str:
    value = prelude_values()[name]
    desc = _VARIABLE_DOCS.get(name, "a built-in variable")
    return (f"{style.bold(name.upper())} — {desc}\n\n{style.bold('DEFAULT')}\n    {name} = {value}\n\n"
            f"{_VARIABLE_NOTE}\n\n{style.bold('SEE ALSO')}\n    --help variables, --help prelude\n")


def _format_color(name: str, chain: list[str], style: _Style) -> str:
    """A color variable's page (`chain` from _color_chain()): what it
    looks like, and where a color goes."""
    m = re.fullmatch(r'theme "(\w+)"', chain[-1])
    value = " = ".join([name, *chain])
    out = []
    if m:
        rgb = _builtin_theme_colors()[m.group(1)]
        desc = f"a theme color: the theme's {_THEME_SLOT_DOCS[m.group(1)]}"
        value += f"\n{style.swatch(rgb)}0x{rgb:06x} with no --template (the built-in Office theme)"
        out += ["", style.bold("DESCRIPTION"),
                _wrap("Kept linked to the deck's theme, not its RGB: the diagram recolors with "
                      "the template.", style.width)]
        see = ("colors", "theme", "lighter", "fill", "stroke", "color")
    else:
        desc, value = "a named color (CSS)", style.swatch(int(chain[-1], 16)) + value
        see = ("colors", "lighter", "fill", "stroke", "color")
    synopsis = (f"fill {name}", f"stroke {name}", f'"string" color {name}',
                f"{name} lighter N%, {name} darker N%")
    return "\n".join([
        f"{style.bold(name.upper())} — {_VARIABLE_DOCS.get(name, desc)}",
        "", style.bold("SYNOPSIS"), _indent("\n".join(synopsis)), *out,
        "", style.bold("DEFAULT"), _indent(value),
        "", _VARIABLE_NOTE,
        "", style.bold("SEE ALSO"), _indent(", ".join(f"--help {s}" for s in see)),
    ]) + "\n"


def _shape_list(style: _Style) -> str:
    """Every preset shape and what it looks like, the description wrapped
    under its own column."""
    import textwrap

    names = sorted(PRESET_NAMES.values(), key=str.lower)
    cell = max(len(n) for n in names) + 2
    width = max(style.width - 2, cell + 32)
    return "\n".join(textwrap.fill(_SHAPE_DOCS[n], width=width, initial_indent=f"  {n:<{cell}}",
                                   subsequent_indent=" " * (2 + cell)) for n in names) + "\n"


def _format_shape(name: str, style: _Style) -> str:
    doc = _SHAPE_DOCS[name]
    body = f"{doc[0].upper()}{doc[1:]}.\n\n{_SHAPE_NOTE}"
    if name.startswith("actionButton"):
        body += " A picture only: no click action is attached."
    see = ["shape", "shapes"]
    m = re.match(r"as (\w+)", doc)  # "as callout1, but ...": see that one too
    if m and m.group(1).lower() in PRESET_NAMES:
        see.insert(0, m.group(1))
    return (f"{style.bold(name)} — a PowerPoint preset shape\n\n"
            f"{style.bold('SYNOPSIS')}\n    [Label:] shape {name} [attribute ...]\n\n"
            f"{style.bold('DESCRIPTION')}\n{_wrap(body, style.width)}\n\n"
            f"{style.bold('HANDLES')}\n{_indent(_shape_handles(name))}\n\n"
            f"{style.bold('SEE ALSO')}\n    {', '.join(f'--help {s}' for s in see)}\n")


def _shape_handles(name: str) -> str:
    """What `adjust` and `tip` set on a preset (`--help NAME`)."""
    rows = []
    for handle, (what, along) in shape_handles(name).items():
        rows.append((f"adjust {handle} L", f"{what}: a length, or a % of the {along}"))
    if name in TIP_CALLOUTS:
        rows.append(("tip at P", "where the tip points" if TIP_CALLOUTS[name] == 0 else "where the leader line ends"))
    for guide, default in ADJUST_VALUES[name]:
        rows.append((f"adjust {guide} V", f"{default} by default (100000 for 1)"))
    if not rows:
        return "none"
    width = max(len(left) for left, _right in rows) + 2
    return "\n".join(f"{left:<{width}}{right}" for left, right in rows)


def _format_list(title: str, rows: list[tuple[str, str]], style: _Style) -> str:
    width = max(len(n) for n, _ in rows) + 2
    return style.bold(title) + "\n\n" + "\n".join(f"  {n:<{width}}{s}" for n, s in rows) + "\n"


_INLINE_CODE = re.compile(r"`([^`]+)`")


# ---------------------------------------------------------------------------
# intro: the way in, for a person or an LLM new to pikslide
# ---------------------------------------------------------------------------

INTRO_EXAMPLE = """\
Client: box "Client" fit
arrow "request" above
Web: box "Web server" bold "(nginx)" small fill accent1 lighter 60% fit
arrow
DB: cylinder "Orders" fit
Cache: box "Cache" stroke dashed fit with .n at 0.5 below Web.s
arrow from Web.s to Cache.n <->"""

_INTRO_BODY = f"""\
INTRO — pikslide in one page

pikslide draws a diagram written as text into a one-slide PowerPoint deck of
native, editable shapes, colored by the deck's theme:

    pikslide diagram.pik diagram.pptx [--template corp.potx] [--png diagram.png]

A program is statements, one per line (or separated by `;`):

    CLASS [attribute ...]    an object: box circle ellipse oval diamond cylinder
                             file dot text line arrow spline arc move,
                             shape NAME, image "PATH", [ ... ] (a block)
    Name: CLASS ...          a labeled object: refer to it as Name, Name.e, ...
    right | down | left | up the direction objects chain in
    name = value             a variable: boxwid = 1, fill = accent2

Names. A label starts with a capital letter (Web: box, then Web.e), a
variable with a lowercase one (gap = 0.3, then Web.e + (gap, 0)).

Placement. Each object goes after the previous one, edge to edge, in the
current direction (right, to start with); a line starts where the previous
object ends. `at P` or `with .EDGE at P` place an object explicitly;
`from P to Q` and `then` shape a line; `chop` ends a line at the edges of
the objects it joins. P is a point: an edge A.n .ne .e .se .s .sw .w .nw .c,
(1, 2), A.e + (0.5, 0), 0.5 below A.s, 1/2<A, B>, a line's A.start, A.end.
Sizes and coordinates: A.wid, A.ht, A.rad, P.x, P.y.

Text. Strings are lines of text, in order: box "Title" bold "note" small;
"say \\"hi\\"" holds a quote, "\\\\" a backslash. A string attribute (bold,
small, above, color C, ...) belongs to the string right before it; the
object's own attributes (ljust, at, fill, ...) can come before, between or
after the strings. `fit` sizes the object to its text. A line's strings sit
at its middle: above or below a level line, and beside an upright one, on
its right with ljust or its left with rjust.

Lines. `stroke` sets a line or outline: box stroke accent2 thick dashed.

Colors. Theme colors follow the deck: accent1..accent6, text1, text2, bg1,
bg2, with `lighter N%` / `darker N%`; CSS names (steelblue, ...) are fixed.

EXAMPLE
{_indent(INTRO_EXAMPLE)}
"""

_INTRO = _INTRO_BODY + """
GOING FURTHER
    --help keywords       every keyword, one line each; then --help WORD
    --help box            a class: synopsis, attributes, defaults (arrow, ...)
    --help attributes     also: flags, colors, shapes, variables, prelude
    --help template       drawing on a --template's slide: layout, content area
    --help llm            the reference in one text, for an LLM to read once
    --check               lay a diagram out without writing: errors, warnings
                          and where each object went, as JSON
"""


# ---------------------------------------------------------------------------
# template: drawing on a --template's slide
# ---------------------------------------------------------------------------

_TEMPLATE = """\
TEMPLATE — drawing on a template's slide

    pikslide diagram.pik [OUTPUT.pptx] --template corp.potx [--layout NAME|ID] [--settings FILE]

With --template, the deck is made from the template: its theme gives the
colors and fonts, and the slide is the template's own size, with the
diagram in its content area. With no --template, the built-in Office theme
stands in (a warning), and the slide is sized to the diagram.

LAYOUT
    The slide's layout, which also picks the master and so the theme. By
    default, the first layout with exactly one placeholder besides its
    title, subtitle, date, footer and slide number: Title and Content, in
    most templates; with no such layout, the first blank one. --layout, or
    `layout` in the settings file, names another, by its name or, all
    digits, its id. A name two layouts share is an error that lists each
    with its id and master, and so is a name no layout has.

CONTENT AREA
    The diagram's top left goes at the content area's top left. It is
    never scaled: one bigger than the area runs past it, with a warning
    that names the objects that do.
    The area is the layout's one content placeholder; else the master's
    body placeholder (on a blank or a two-column layout); else the area
    below the layout's title, down to its footer; else the whole slide.
    To put the diagram somewhere else, choose another layout. A layout
    named with --layout or `layout` keeps its title; the diagram takes the
    place of its content placeholders, and a warning says if it is on the
    title.

SETTINGS FILE
    <template name>.theme.pik beside the template, or --settings FILE:
    definitions only, read after the prelude and before the program.

        layout         = "Title and Content"   # or its id
        typeface       = "BIZ UDPゴシック"
        medium         = 12pt
        primary        = text2

    `layout` can be set only here, never in a program: a .pik doesn't
    choose the deck's structure.

THE TEMPLATE'S OWN DEFAULTS
    Its theme's default shape (PowerPoint's Set as Default Shape) sets
    margin and vmargin from its text insets. The order is the prelude, the
    template, the settings file, the program.

SEE ALSO
    --help margin, --help vmargin
"""


# ---------------------------------------------------------------------------
# llm: the whole reference in one text, to read once
# ---------------------------------------------------------------------------

# The entries' descriptions as --help llm gives them: terse, for an LLM
# rather than a person, each saying all its entry's does (a test holds
# every entry with a description to one here).
_LLM_BODIES = {
    "box": "Rectangle; radius rounds corners.",
    "circle": "Circle; width, height, radius, diameter D all keep it round.",
    "ellipse": "Ellipse.",
    "oval": "Box with half-circle ends: corner radius half its shorter side (radius: an error).",
    "diamond": "Square on its point.",
    "cylinder": "Cylinder; radius = end depth.",
    "file": "Page, top-right corner folded down; radius = fold size.",
    "dot": "Small filled circle, e.g. to mark a point.",
    "text": "No fill, no outline, sized by its strings. A statement starting with a string is a text too: "
            '`"hello" at (1, 1)`.',
    "shape": "One of PowerPoint's ~180 presets (chevron, roundRect, wedgeRectCallout, ...), case-insensitive. "
             "Like a box (default size, attributes, edges of its bounding box). Text goes in the preset's text "
             "area, often < box (diamond: middle half); fit and the overflow warning follow it. --help shapes "
             "lists all; --help NAME: one, and its handles.",
    "image": "Picture; PATH relative to the source file. Width or height given → other follows aspect ratio; "
             "neither → fits in boxwid × boxht. SVG needs rsvg-convert on PATH (PNG fallback).",
    "block": "Statements inside laid out on their own; block placed as one object, their bounding box. Inner "
             "names via its label (Outer.Inner). Draws nothing itself.",
    "line": "From the previous object's exit, in the current direction, unless its path says otherwise. "
            "Strings at the middle of its bounding box: a bent line's on no segment, so label a straight "
            "`line`, then `arrow` on from its end.",
    "arrow": "Line, head at end (->); <- / <-> move heads; start/end set their kinds.",
    "spline": "Smooth curve through each point of its path, as PowerPoint's Curve; points editable. Two points "
              "= straight.",
    "arc": "Turns left, right with cw; next object goes the way it turned.",
    "move": "Invisible line: moves where the next object goes.",
    "width": "Width in inches; N% = percent of current.",
    "height": "Height in inches; N% = percent of current.",
    "radius": "Circle's/arc's radius; box's (file's) corner radius; cylinder's end depth.",
    "stroke": "Line/outline look: color first (optional), then thickness, thick, thin, dashed, dotted, solid, "
              "invis, these only after stroke. Error on an object drawing no line (text, image, move, block). "
              "As a variable: default line color.",
    "thickness": "Stroke width, inches (a stroke attribute). As a variable: default.",
    "invis": "Hides line/outline (text still shows).",
    "dashed": "Dashes of given length (default dashwid).",
    "dotted": "Dots spaced by given length (default dashwid).",
    "fill": "Fills interior; a line only with close, else error. As a variable: default.",
    "color": "String attribute: colors only the string before it. As a variable: default text color. "
             "Line/outline color: stroke.",
    "href": "String attribute: the string before it links to TARGET; underlined, in the theme's hyperlink color "
            "(hlink), or its own color if given. TARGET: URL (https://, mailto:), file path from the deck, #next "
            "#previous #first #last (slide show), #3 (slide 3; the deck pikslide writes has one slide: else left "
            "out, a warning). Whole object: link.",
    "link": "Object attribute: the object links to TARGET in a slide show, looks no different. Line: its labels "
            "too; block: each object in it without its own. Error on move, string-less text. TARGET as href. One "
            "string: href.",
    "theme": "Deck's theme color, kept linked: recolors with the template. SLOT = OOXML scheme color (accent1-6, "
             "tx1, tx2, bg1, bg2, hlink, folHlink, ...); usual ones are also variables (accent1, text1, ...).",
    "lighter": "Tint (lighter) / shade (darker), as PowerPoint's theme color variants.",
    "none": "No color: no fill, or no stroke.",
    "above": "String attribute: string above (below) object's center or the line, stacking with others there. "
             "In a position: that far above (below) a point.",
    "aligned": "Line's attribute, all labels: each turned to the line's direction, never upside down; above/below "
               "on either side of the line, ljust/rjust from its ends along it. Only a line, arrow or move of one "
               "segment.",
    "ljust": "Object attribute, all strings: aligned on left (right) edges, margin in from a closed shape's "
             "left (right) side or a line's left (right) end. On a text, at P = its left (right) edge at P. Not "
             "both.",
    "center": "String attribute: centered, on the center line. As an edge: object's center (.c).",
    "small": "The three text sizes (big = large); last on a string wins. As variables: the sizes, in points.",
    "from": "Where a line starts and (another segment) ends. An object (to B) = its center; with chop, its "
            "edge facing the line.",
    "up": "Alone: changes current direction (objects chain edge to edge). On a line: moves its path that way. "
          "In a position: N left of P = N inches left of P.",
    "chop": "Ends a line at its from/to object, not center: circle, ellipse where it crosses the outline; "
            "else at the compass point facing it (.ne, ...), maybe off the outline (attach to end on it).",
    "attach": "Line → connector; ends follow objects when moved. End attaches at a site (box .n .e .s .w; "
              "circle's 8 compass points) of its from/to object, else the one there; can't → warning. path "
              "elbow: right angles, as PowerPoint; path curved: curves along that route.",
    "arrowheads": "Head at that end, whatever ->, <-, <-> say. open = V; diamond, oval centered on the end. "
                  "Grows with line thickness; small/large shrink/enlarge.",
    "vertical": "Each string a column, first on the right; East Asian characters upright, others turned.",
    "group": "Its objects move together in PowerPoint.",
    "same": "Copies size and style from the previous object of the same class, or the one named.",
    "fit": "Size to text (deck's fonts) + margin each side, vmargin top/bottom. Text area < box (circle, "
           "diamond, flowChartInputOutput's slanted ends) → made bigger to match.",
    "adjust": "shaft.width, head.length (block arrows, homePlate, chevron): length or % of their side. Or the "
              "preset's own names (adj1, ...): 100000 = 1. tip points a callout. --help NAME lists a preset's "
              "handles.",
    "rotate": "Clockwise about center, or mirrored in its box, as PowerPoint. wid, ht size it unturned; edges "
              "and A.wid, A.ht as drawn.",
    "edges": "Bounding-box compass points: n ne e se s sw w nw (north, east, ...; top = t = n, bottom = bot = "
             "s), c (center). A line also: start, end. n..nw, north..west, c, t, bot: points only after a dot, "
             "before of, after with, after a go/then amount; else ordinary names (w = 0.5; A.w + (w, 0)).",
    "x": "Coordinates only after a dot; else ordinary names: x = A.x.",
    "of": "Point fraction F of the way from P to Q (0.5 = middle).",
    "first": "Nth (1st, 2nd, ...; first) object of a class, from the start, or from the end with last. "
             "previous = object just before.",
    "functions": "cos, sin take degrees; atan2 gives them: angle from (0, 0) to (X, Y), -180 to 180, "
                 "counterclockwise from right. A line's: atan2(B.y - A.y, B.x - A.x).",
    "define": "Macro; $1..$9 in BODY = arguments. Name: lowercase first, not an existing variable. An "
              "argument or body that is an expression = one value, as in parentheses: `5 - $1` with `1 + 1` → 3; "
              "else pasted as text. Body labels objects → write them in a block: P: pair labels it, P.A = its A.",
    "include": "Reads variables and macros from PATH (relative to the file, or an --include-path directory, "
               "or else one pikslide ships: figures.pik, dfd.pik). An included file can't draw.",
}

# The intro and the opening as --help llm gives them: a line a paragraph,
# terse; the intro saying all INTRO says, but GOING FURTHER.
_LLM_OPENING = (
    "Write the diagram from this text alone; check it with `pikslide FILE --check`, not by unzipping the "
    ".pptx. It prints JSON: errors, most naming a `pikslide --help TOPIC`; warnings, each with the objects "
    "named (overlapping objects, text, lines among them); the slide: left and top edges, wid, ht, "
    "placeholders (none without --template), nothing else on it; where each object went: x, y, wid, ht as "
    "A.x, A.y, A.wid, A.ht (and a callout's tip and leader line), or a line's points and labels."
)
_LLM_INTRO = f"""\
INTRO — pikslide in one page
pikslide draws a diagram written as text into a one-slide PowerPoint deck of native, editable shapes, colored by the deck's theme: pikslide diagram.pik diagram.pptx [--template corp.potx] [--png diagram.png]
Program = statements, one per line (or ;):
CLASS [attribute ...]  object: box circle ellipse oval diamond cylinder file dot text line arrow spline arc move, shape NAME, image "PATH", [ ... ] (block)
Name: CLASS ...  labeled object: refer as Name, Name.e, ...
right | down | left | up  direction objects chain in
name = value  variable: boxwid = 1, fill = accent2
Names: label starts uppercase (Web: box → Web.e); variable lowercase (gap = 0.3 → Web.e + (gap, 0)).
Placement: each object follows the previous, edge to edge, in the current direction (initially right); a line starts where the previous object ends. at P / with .EDGE at P place explicitly; from P to Q and then shape a line; chop ends a line at the joined objects' edges. P: edge A.n .ne .e .se .s .sw .w .nw .c, (1, 2), A.e + (0.5, 0), 0.5 below A.s, 1/2<A, B>, a line's A.start, A.end. Sizes, coordinates: A.wid, A.ht, A.rad, P.x, P.y.
Text: strings = lines of text, in order: box "Title" bold "note" small; "say \\"hi\\"" = a quote, "\\\\" = a backslash. A string attribute (bold, small, above, color C, ...) applies to the string just before it; object attributes (ljust, at, fill, ...) go before, between or after strings. fit sizes the object to its text. A line's strings sit at its middle: above/below a level line; beside an upright one, right with ljust, left with rjust.
Lines: stroke sets line/outline: box stroke accent2 thick dashed.
Colors: theme colors follow the deck: accent1..accent6, text1, text2, bg1, bg2, with lighter N% / darker N%; CSS names (steelblue, ...) fixed.
EXAMPLE
{INTRO_EXAMPLE}"""



def llm_text() -> str:
    """What it takes to write a diagram, in one plain text for an LLM to
    read once: the intro, every keyword entry, the variables, the theme
    colors and the preset shapes' names. Laid out for an LLM, not a
    person: no indentation, no wrapping, no padding, no blank lines but
    between parts, and a section labeled in a word on its own line
    (_llm_entry()), so that it is as short as it says what it says. The
    same whatever the terminal, so a version always prints the same bytes
    and a prompt holding it can be cached.

    It's kept short, since an LLM's every turn after reading it reads it
    again, and under 30,000 characters, which Claude Code returns from a
    command as it is: longer, it saves the output to a file for the LLM to
    read back, with numbered lines, at about a quarter more tokens. Left
    out, with a line pointing to each: the CSS color names (an LLM knows
    them), the template page and the shapes' descriptions. And the
    prelude's source and the lists (summaries of the entries)."""
    values = prelude_values()
    shapes = sorted(PRESET_NAMES.values(), key=str.lower)
    builtin = _builtin_theme_colors()
    shown: dict[str, str] = {}
    return "\n".join([
        f"PIKSLIDE {version('pikslide')} — the language reference in one text (pikslide --help llm)",
        _LLM_OPENING,
        "",
        _LLM_INTRO,
        "",
        "KEYWORDS",
        *(_llm_entry(e, shown) for e in ENTRIES),
        "",
        "VARIABLES (NAME = VALUE to change)",
        *(f"{n} = {values[n]} — {d}" for n, d in _VARIABLE_DOCS.items() if n in values),
        "",
        'COLORS (fill C, stroke C, "string" color C)',
        "Theme colors (follow the deck's theme; RGB as in the built-in Office theme):",
        *(f"{name} = {value} (0x{builtin[value.split(chr(34))[1]]:06x})" for name, value in _theme_colors().items()),
        'theme "SLOT": any OOXML scheme color; COLOR lighter N% / darker N% for tints. none, off: no color.',
        f"Named colors: all {len(_css_colors())} CSS color names (steelblue, tomato, ...); "
        "pikslide --help colors lists them",
        "",
        f"PRESET SHAPES ({len(shapes)}) (shape NAME; pikslide --help NAME describes one)",
        _SHAPES_NOTE,
        " ".join(shapes),
        "",
        "TEMPLATE",
        "Drawing on a --template's slide (layout, content area, settings file): pikslide --help template",
        "",
        "FIGURES",
        'Macros for a diagram whose shape is the point, after include "figures.pik": '
        + ", ".join(_figure_names(e) for e in figure_entries())
        + ". pikslide --help figures, then --help NAME; look for one before drawing such a shape by hand.",
        "",
        "RECIPES",
        "A whole diagram of each kind, to copy and adapt, its symbols and layout in comments: pikslide --help "
        "flowchart, --help architecture, --help dfd (--help recipes lists them). Read the one for the kind "
        "you draw before drawing it.",
        "",
        "DATA FLOW DIAGRAMS",
        'Macros for a DFD\'s parts, after include "dfd.pik": a process, a data store and an external entity, '
        "DeMarco/Yourdon (dfdprocess, dfdstore, dfdentity) or Gane-Sarson (dfdgsprocess, dfdgsstore, "
        "dfdentity). pikslide --help dfd, then --help NAME; draw a DFD's parts with them, its flows as arrows.",
        "",
    ])


def _llm_entry(entry: Entry, shown: dict[str, str]) -> str:
    """An entry as `--help llm` has it: its heading, then a line each,
    labeled, for its other names, its synopsis, its description, its
    sections and its example, its description its terse one
    (_LLM_BODIES). `shown` is the sections given so far, by
    their text, each to the entry it was given under: one given before
    (the classes share their ATTRIBUTES) is just `as BOX`. No DEFAULTS
    (VARIABLES lists them all), no color list (COLORS) and no SEE ALSO."""
    out = [f"{entry.names[0].upper()} — {entry.summary}"]
    if len(entry.names) > 1:
        out.append(f"also: {', '.join(entry.names[1:])}")
    if entry.synopsis:
        out.append(f"syntax: {' | '.join(entry.synopsis)}")
    if entry.body:
        out.append(_LLM_BODIES[entry.names[0]])
    for heading, text in entry.sections:
        if text == "{colors}":
            continue
        if text in shown:
            out.append(f"{heading.lower()}: as {shown[text]}")
            continue
        shown[text] = entry.names[0].upper()
        out += [f"{heading.lower()}:", *_llm_rows(text)]
    if entry.example:
        first, *rest = entry.example.splitlines()
        out += [f"e.g. {first}", *rest]
    return "\n".join(out)


def _llm_rows(text: str) -> list[str]:
    """A table, or a block of code, without its indentation: a row that
    goes on, indented further, on the next line is one line, and its
    columns are two spaces apart."""
    rows = [line for line in text.splitlines() if line.strip()]
    base = min(len(line) - len(line.lstrip()) for line in rows)
    out: list[str] = []
    for line in rows:
        row = re.sub(r" {3,}", "  ", line.strip())
        if out and len(line) - len(line.lstrip()) > base:
            out[-1] += " " + row
        else:
            out.append(row)
    return out



# ---------------------------------------------------------------------------
# Hints: which topic helps with an error
# ---------------------------------------------------------------------------

_LAYOUT_ERROR_TOPICS = (
    ("slide layout", ("template",)),
    ("in a template's settings file", ("template",)),
    ("no such variable", ("variables", "colors")),
    ("unknown theme slot", ("theme",)),
    ("unknown preset shape", ("shapes",)),
    ("image", ("image",)),
    ("undefined object", ("last",)),
    ("nth/last reference", ("last",)),
    ("'this'", ("this",)),
    ("'alt'", ("alt",)),
    ("'link'", ("link",)),
    ("'href'", ("href",)),
    ("color", ("colors",)),
)


def layout_error_topics(message: str) -> list[str]:
    """The help topics for a layout error `message`."""
    for fragment, topics in _LAYOUT_ERROR_TOPICS:
        if fragment in message:
            return list(topics)
    return []


def syntax_error_topics(source_line: str, near: str) -> list[str]:
    """The help topics for a syntax error on `source_line`, near the token
    `near`: the statement's class or keyword, and the keyword at the error
    if it has an entry; else the keyword list."""
    entries = _entry_index()
    words = re.findall(r"[A-Za-z_][\w]*|\[", re.sub(r"^\s*[A-Z]\w*\s*:", "", source_line))
    topics = []
    for word in (words[:1] + [near]):
        if word and word.lower() in entries and word.lower() not in topics:
            topics.append(word.lower())
    return topics or ["keywords"]


def hint(topics: list[str]) -> str:
    return "see: " + ", ".join(f"pikslide --help {t}" for t in topics)


# ---------------------------------------------------------------------------
# Topics
# ---------------------------------------------------------------------------

_LISTS = {
    "keywords": "every reserved word, with what it's for",
    "classes": "the object classes",
    "attributes": "the attributes objects take",
    "flags": "the string attributes",
    "colors": "color names and theme colors",
    "shapes": "PowerPoint preset shapes, for `shape NAME`, and what each looks like",
    "variables": "the built-in variables and their defaults",
    "prelude": "the prelude itself: every built-in definition",
    "figures": 'macros for cycles, chevrons, pyramids, funnels, Venn diagrams, a matrix, hubs: include "figures.pik"',
    "dfd": 'macros for a data flow diagram\'s processes, data stores and external entities, and its recipe',
    "recipes": "a whole diagram of each kind, to copy and adapt: flowchart, architecture, dfd",
}
_PAGES = {"intro": "start here: the language in one page, with an example",
            "template": "drawing on a --template's slide: layout, content area, settings file",
            "llm": "all it takes to write a diagram, in one text: for an LLM to read once"}
_ALIASES = {"colours": "colors", "keyword": "keywords", "class": "classes", "attribute": "attributes",
            "recipe": "recipes", "cookbook": "recipes",
            "text-flags": "flags", "variable": "variables", "vars": "variables", "presets": "shapes",
            "topics": "help",
            "settings": "template", "content": "template"}


def _entry_index() -> dict[str, Entry]:
    return {name.lower(): e for e in ENTRIES for name in e.names}


def topics_text(style: _Style | None = None) -> str:
    style = style or _Style(tty=False)
    rows = [(k, v) for k, v in _PAGES.items()] + [(k, v) for k, v in _LISTS.items()]
    return (style.bold("Help topics") + "  (pikslide --help TOPIC)\n\n"
            + "\n".join(f"  {k:<12}{v}" for k, v in rows)
            + "\n\n  and any keyword, built-in variable, color or preset shape, e.g. box, arrow, chop, fill,"
            "\n  ljust, boxwid, accent1, cyan, callout1\n")


def render(topic: str, style: _Style) -> str | None:
    """The help text for `topic`, or None if there's no such topic."""
    key = topic.lower()
    key = _ALIASES.get(key, key)
    entries = _entry_index()
    values = prelude_values()
    if key == "help":
        return topics_text(style)
    if key == "intro":
        return _INTRO
    if key == "template":
        return _TEMPLATE
    if key == "llm":
        return llm_text()
    if key == "prelude":
        return prelude_text()
    if key == "figures":
        return _figure_list(style)
    if key == "recipes":
        return _recipe_list(style)
    if key == "dfd":
        return (_dfd_list(style) + "\n" + style.bold("Recipes") + "  (a whole DFD in each notation, to copy and "
                "adapt)\n\n" + "\n".join(recipe_text(name) for name in RECIPE_FILES["dfd"]))
    if key in RECIPES:
        return recipe_text(key)
    macros = _macro_entries()
    if key in macros:
        return _format_entry(macros[key], style)
    if key == "colors":
        return style.bold("Colors") + "  (fill COLOR, color COLOR)\n\n" + _color_list(style) + "\n"
    if key == "shapes":
        return (style.bold(f"Preset shapes ({len(PRESET_NAMES)})") + "  (shape NAME)\n\n"
                + _wrap(_SHAPES_NOTE, style.width, 0) + "\n\n" + _shape_list(style))
    if key == "variables":
        rows = [(n, f"{values[n]:<10} {d}") for n, d in _VARIABLE_DOCS.items() if n in values]
        return _format_list("Built-in variables  (NAME = VALUE to change)", rows, style) + (
            "\n  and the color names: --help colors\n")
    if key in ("keywords", "classes", "attributes", "flags"):
        group = {"keywords": None, "classes": "class", "attributes": "attribute", "flags": "flag"}[key]
        rows = [(", ".join(e.names), e.summary) for e in ENTRIES if group is None or e.group == group]
        return _format_list(key.capitalize(), rows, style)
    if key in entries:
        return _format_entry(entries[key], style)
    if key in values:
        chain = _color_chain(key)
        return _format_color(key, chain, style) if chain else _format_variable(key, style)
    if key in PRESET_NAMES:
        return _format_shape(PRESET_NAMES[key], style)
    return None


def _all_topics() -> list[str]:
    return list(dict.fromkeys([*_PAGES, *_LISTS, *RECIPES, *_entry_index(), *_macro_entries(),
                               *prelude_values(), *PRESET_NAMES]))


def show(topic: str | None) -> int:
    """Print `topic`'s help (or the topic list), paged on a terminal.
    Returns the exit status."""
    tty = sys.stdout.isatty()
    style = _Style(tty=tty, width=shutil.get_terminal_size((80, 24)).columns)
    if topic is None:
        _page(topics_text(style), tty)
        return 0
    text = render(topic, style)
    if text is None:
        near = difflib.get_close_matches(topic.lower(), _all_topics(), n=4)
        hint = f" -- did you mean {', '.join(near)}?" if near else ""
        print(f"error: no help for {topic!r}{hint}\n", file=sys.stderr)
        print(topics_text(), file=sys.stderr)
        return 1
    _page(text, tty)
    return 0


def _page(text: str, tty: bool) -> None:
    """Through $PAGER (default `less -R`) when it won't fit a terminal."""
    if tty and text.count("\n") >= shutil.get_terminal_size((80, 24)).lines:
        pager = os.environ.get("PAGER") or "less -R"
        try:
            subprocess.run(pager, shell=True, input=text.encode("utf-8"), check=False)
            return
        except OSError:
            pass
    sys.stdout.write(text)
