# pikslide language grammar (BNF)

This document defines the pikslide language: its lexical grammar, its
syntax in BNF/EBNF, and a short account of what the constructs mean. For
*why* the constructs exist and how they map to PowerPoint, see
[spec.md](spec.md).

This document describes the target language. Every rule here is
implemented. Two reserved words, `mono` and `monospace`, are
used by no rule (see [Reserved words](#reserved-words)).

## Notation

- `::=` defines a rule; `|` separates alternatives.
- `[ x ]` — `x` is optional.
- `{ x }` — zero or more repetitions of `x`.
- `( x | y )` — grouping.
- `"literal"` — a literal token or keyword.
- `(* ... *)` — a comment.
- `UPPERCASE` names are terminals produced by the lexer (see
  [Lexical grammar](#lexical-grammar)); e.g. `NUMBER`, `STRING`, `PLACENAME`
  (an identifier starting with an uppercase letter), `ID` (starting
  lowercase).
- Other terminals are keywords, written as their lowercase spelling in
  quotes.

## Lexical grammar

The lexer (`pikslide.pik.tokens.Lexer`) turns raw source text into a flat
list of tokens. Whitespace and comments are discarded; everything else
becomes a token.

```
blank           ::= " " | TAB | FF | CR
                   | comment
                   | "\" { " " | TAB | CR } NEWLINE        (* line continuation *)
comment         ::= "#" { not-newline }
                   | "//" { not-newline }
                   | "/*" { any } "*/"

EOL             ::= NEWLINE | ";"

STRING          ::= '"' { not-quote-or-backslash | "\" any } '"'

NUMBER          ::= decimal [ unit ]
                   | "0" ( "x" | "X" ) { hexdigit }        (* no unit; a color literal *)
decimal         ::= ( digit { digit } [ "." { digit } ] | "." digit { digit } )
                    [ ( "e" | "E" ) [ "+" | "-" ] digit { digit } ]
unit            ::= "in" | "cm" | "mm" | "pt" | "px" | "pc"

NTH             ::= digit { digit } ( "st" | "nd" | "rd" | "th" )
                   | "first"

ID              ::= lower { alnum | "_" }                   (* not a keyword or CLASSNAME *)
                   | ( "_" | "$" | "@" ) { alnum | "_" }
PLACENAME       ::= upper { alnum | "_" }
PARAMETER       ::= "$" ( "1" | … | "9" )                   (* only inside macro bodies *)

CLASSNAME       ::= "arc" | "arrow" | "box" | "circle" | "cylinder" | "diamond"
                   | "dot" | "ellipse" | "file" | "line" | "move" | "oval"
                   | "spline" | "text"

ASSIGN          ::= "=" | "+=" | "-=" | "*=" | "/="
LARROW/RARROW/LRARROW
                ::= "<-" | "->" | "<->"                     (* also "←" "→" "↔" and
                                                               "&larr;" "&rarr;" "&leftrightarrow;" … *)
punctuation     ::= "(" | ")" | "[" | "]" | "," | ":" | "+" | "-" | "*" | "/"
                   | "%" | "<" | ">" | "=="
CODEBLOCK       ::= "{" { any-balanced } "}"                (* only after "define" ID *)
```

Notes:

- **Lengths are inches.** A `NUMBER` with a unit is converted to inches
  (`px` = 1/96 in, `pt` = 1/72 in, `pc` = 1/6 in, `cm` = 1/2.54 in). A bare
  number is already inches. A hex number is a color literal.
- **`ID` vs `PLACENAME`.** An identifier starting with a lowercase letter is
  looked up first among the keywords, then among `CLASSNAME`s, and is an
  `ID` otherwise. An identifier starting with an uppercase letter is always a
  `PLACENAME`: an object label.
- **The `.` token.** The lexer looks at what follows a `.` and yields one of
  four tokens, all written `"."` in the grammar below: before the name of
  a point (`.e`, `.start`), before `x`/`y` (`.x`), before
  any other lowercase word (a property such as `.width`), and before an
  uppercase letter (a sub-object: `Outer.Inner`).
- **Keyword aliases.** `wid`=`width`, `ht`=`height`, `rad`=`radius`,
  `invis`=`invisible`, `previous`=`last`; compass words
  `north`/`south`/`east`/`west` = `n`/`s`/`e`/`w`; `bot` = `bottom`; `t` =
  `top`; `c` = `center`.
- **Names of points and coordinates.** `n`, `ne`, `e`, `se`, `s`, `sw`,
  `w`, `nw`, `north`, `east`, `south`, `west`, `c`, `t` and `bot` (an
  `edge-name`), and `x` and `y`, aren't keywords: each is an `ID`, and a
  point or a coordinate only where one can stand (see
  [Positions](#positions-places-and-object-references)).

## Macros

`define NAME { ... }` and its invocations (`NAME` or `NAME(arg, ...)`) are
expanded by a separate pass (`pikslide.pik.macros`) *before* parsing, so
they never appear in the grammar below — by the time the parser runs,
every macro invocation has already been replaced by its expanded body.

```
macro-definition ::= "define" ID CODEBLOCK
macro-call       ::= ID [ "(" [ macro-arg { "," macro-arg } ] ")" ]
```

- The macro name is an `ID`, so it starts with a **lowercase** letter
  (`define box2 { … }`). A reserved word written as one is an error that
  says so (`'path' is a reserved word: a macro needs another name`), and so
  is an `edge-name`, `x` or `y`: a macro would replace it wherever it's
  written, `A.n` too.
- The `(` of an invocation must touch the name. `pair (a)` invokes `pair`
  with no arguments, then continues with `(a)`.
- Inside the body, `$1`…`$9` are the arguments; up to nine are allowed.
  Substitution doesn't reach inside `STRING` tokens: an already-tokenized
  string is opaque to macro expansion, so `$1` written inside a quoted
  string stays literal text, not a substitution.
- **An expression is one value.** An argument that is an `expr` with an
  operator outside parentheses is pasted in as if in parentheses, and so
  is a body that is one alone: with `define row { 5 - $1 }`, `row(1 + 1)`
  is `5 - (1 + 1)`, which is 3, and with `define gap { 0.5 + 0.5 }`,
  `5 - gap` is 4. pikchr pastes both in as text, making the first
  `5 - 1 + 1`, 5: a diagram written by an LLM easily has such a call,
  and the misplaced object it makes says nothing of the macro. An
  argument or a body that isn't an `expr`, such as attributes
  (`fill red`, `wid 1 + 1`) or a position, is pasted in as text.
- **A macro that labels objects writes them in a block**,
  `define m { [ A: box … ] }`: their names stay in it, a block being a
  name scope of its own, and a labeled call labels the block, so after `P: m()`, `P.A` is its `A`,
  however many times `m` is called. Labeled outside a block, a body's
  objects join the caller's names: called twice, its `A` is `A` and
  `A-2` on the slide ([spec.md](spec.md) §3.1), and `A` then means the
  second.
- The body replaces the call without its leading and trailing newlines
  (or `;`), so it joins the call's own statement however it's laid out:
  `P: pair` labels the first statement of `pair`, even when the body
  starts on the line after `{`.
- An error inside an expansion points at the body, inside the `define`,
  in the file the `define` is in.
- Recursion is an error; nesting is limited to 50 levels.
- **A macro name must not already be a variable.** A reserved word can
  never collide, since it can't name a macro (above). An ordinary `ID`
  can: without this check,
  `define boxwid { 99 }` would fail only downstream and confusingly
  (`boxwid = 2` expands to `99 = 2`, a syntax error at `99`, not at the
  real cause), and `define legend { fill }` then `legend = 5` would not
  fail at all — it would silently expand to `fill = 5`, changing the
  default fill color instead of setting a variable named `legend`
  (checked, before this guard existed). Because a diagram may be written
  by an LLM, and the prelude (§3.7) defines many names, this is checked at
  the `define` itself — against every variable already assigned by the
  prelude, a settings file, an earlier `include`, or earlier in the same
  program — instead of only surfacing, unreliably, at each later use.

### Includes

`include "path"` is resolved in this same pass, before parsing, so the
`include` statement never reaches the parser either. Macros defined by the
included file join the same macro table and are visible from the `include`
line onward. An included file is not a full `document`; it has its own,
narrower start symbol:

```
include-file    ::= [ include-item { EOL include-item } ]

include-item    ::= lvalue ASSIGN value                         (* fill = …, boxwid = 1.2 *)
                   | "include" STRING
                   | (* empty *)
```

together with `define` blocks, which the macro pass consumes wherever they
appear. Anything else in an included file — an object, a label, a
`direction` — is an error, so an include can change *definitions* but can
never place anything. Path resolution, containment and cycle rules are in
[spec.md §3.6](spec.md#36-shared-definitions-include).

The **prelude** is read the same way, as an implicit `include-file` before
the document. It defines the color names, the built-in default variables
(`boxwid`, `linewid`, …) and the text sizes ([spec.md](spec.md) §3.7). A
template's settings file ([spec.md](spec.md) §3.8) is read the same way,
after the prelude.

## Document

```
document        ::= statement-list

statement-list  ::= statement { EOL statement }

statement       ::= direction
                   | lvalue ASSIGN value
                   | PLACENAME ":" unnamed-statement
                   | PLACENAME ":" position
                   | unnamed-statement
                   | "include" STRING                (* resolved before parsing, see Macros *)

direction       ::= "up" | "down" | "left" | "right"

lvalue          ::= ID | "fill" | "color" | "stroke" | "thickness"
                   | "small" | "medium" | "large"    (* the text sizes *)
```

A `PLACENAME ":"` label is followed by either an *object*
(`unnamed-statement`, when the next token is `CLASSNAME`/`STRING`/`"["`,
or `shape`/`image`) or a bare *position* (naming a point in space) —
there's no ambiguity between the two, since no `position` alternative
starts with those tokens.

## Objects

```
unnamed-statement ::= basetype { text } attribute-list

text            ::= STRING { string-attr }

basetype        ::= CLASSNAME
                   | STRING { string-attr }
                   | "[" statement-list "]"
                   | "shape" preset-name
                   | "image" STRING

preset-name     ::= ID | CLASSNAME                   (* an OOXML preset geometry name,
                                                        e.g. chevron, roundRect, ellipse *)

string-attr     ::= "center" | "above" | "below"
                   | "italic" | "bold"
                   | "big" | "small" | "major" | "medium" | "large"
                   | "color" color-value
                   | "href" STRING                   (* a hyperlink's target *)
                   | "bullet" [ bullet-kind ] [ "level" NUMBER ]   (* a list's item *)
                   | "number" [ number-kind ] [ "level" NUMBER ]
bullet-kind     ::= "circle" | "square" | "box" | "diamond" | "arrow" | "check"
number-kind     ::= "paren" | "circled" | "alpha" | "roman"
```

An object's strings can come right after its class, before a leading
`relexpr`, and anywhere among its attributes after it (`attribute ::=
text`, below): `arrow "yes" 0.4 ljust` and `arrow 0.4 "yes" ljust` are
the same arrow. Only `alt`, `link`, `href` and `theme` take a `STRING`,
one each, and no `expr` or `position` holds one, so any other `STRING`
among the attributes is a line of text. A `string-attr` belongs to the `STRING`
right before it, and to no other: none of them is an object attribute,
so `ljust` is the object's and `above` its string's wherever they're
written.

`preset-name` allows `CLASSNAME` because some preset names (`ellipse`,
`diamond`, `line`, `arc`) are also class names and lex as such.

An `attribute` list may optionally start with one leading `relexpr` and
no keyword — e.g. the `150%` in `arrow 150%` — meaning "move this far in
the current direction":

```
attribute-list  ::= [ relexpr ] { attribute }

attribute       ::= numprop relexpr
                   | "fill" color-value
                   | "stroke" stroke-attrs
                   | [ "go" ] direction optrelexpr
                   | [ "go" ] direction ( "until" "even" | "even" ) "with" position
                   | "go" optrelexpr ( "heading" expr | edge-name )
                   | "then" [ optrelexpr ( "heading" expr | edge-name ) ]
                   | "close"
                   | "chop"
                   | "from" position
                   | "to" position
                   | boolprop
                   | "ljust" | "rjust"
                   | "top" | "bottom"                (* objects with text *)
                   | "aligned"                       (* a line of one segment *)
                   | arrowdir
                   | ( "start" | "end" ) arrowhead [ "small" | "large" ]   (* lines only *)
                   | "at" position
                   | "with" [ "." ] edge "at" position
                   | "same" [ "as" object ]
                   | "fit"
                   | "behind" object
                   | "alt" STRING                    (* image only *)
                   | "link" STRING                   (* a click target's target *)
                   | "adjust" handle-name relexpr    (* preset shapes only *)
                   | "tip" "at" position             (* callouts only *)
                   | "rotate" expr                   (* preset shapes only *)
                   | "vertical"                      (* objects with text *)
                   | "wrap"                          (* objects with text *)
                   | "flipH" | "flipV"               (* preset shapes only *)
                   | "attach"                        (* lines and arrows only *)
                   | "path" connector-path           (* with attach only *)
                   | text

numprop         ::= "width" | "height" | "radius" | "diameter"
handle-name     ::= word { "." word }                (* head.length, adj1 *)
boolprop        ::= "cw" | "ccw"
                   | "group"                          (* blocks only *)
connector-path  ::= "straight" | "elbow" | "curved"

stroke-attrs    ::= [ color-value ] { stroke-attr }  (* at least one of the two *)
stroke-attr     ::= "thickness" relexpr
                   | dashprop [ expr ]
                   | "thick" | "thin" | "solid" | "invis"
dashprop        ::= "dashed" | "dotted"
arrowdir        ::= "<-" | "->" | "<->"
arrowhead       ::= "triangle" | "open" | "stealth" | "diamond" | "oval" | "none"

relexpr         ::= expr [ "%" ]
optrelexpr      ::= [ relexpr ]
```

A `word` of a `handle-name` is an `ID` or a reserved word (`shaft.width`,
where `width` is one), with no space round its dots.

`"then"` with nothing following (no amount, no heading/edge point) is a
complete attribute on its own: it marks a new path segment without
moving yet.

`stroke` groups everything about an object's line or outline. Its color
can only come first, so that a `dashed`/`dotted` length is never taken
for it. `thickness`, `thick`, `thin`, `solid`, `invis`, `dashed` and
`dotted` are valid only inside `stroke`; arrowheads stay outside it.

## Colors

```
value           ::= STRING
                   | color-value

color-value     ::= color-base { color-mod }         (* at most one of each kind *)

color-mod       ::= ( "lighter" | "darker" ) expr "%"
                   | "transparent" expr "%"          (* a fill's only *)

color-base      ::= "theme" STRING
                   | "none" | "off"
                   | rvalue

rvalue          ::= expr                             (* a color name is an ID *)
```

A color is a value of its own type, distinct from a number. It is a hex
literal (`0xff0000`), a theme color (`theme "accent1"`), `none` or `off`, or
the value of a variable that holds one. `lighter` and `darker` apply to any
color, and so does `transparent`, for a fill. The names of the theme's slots (`accent1`, `text1`, …) are ordinary
variables defined by the prelude, not words of the language: the language has
only `theme`, which takes a slot name as a string, so the set of slots is data
([spec.md](spec.md) §3.3).

Color names are ordinary variables (`ID`) defined by the prelude, which is
read as an `include-file` before the document (see [spec.md](spec.md)
§3.7). `red`, `lightblue` and the other CSS names can be overridden
(`red = 0xcc0000`) and added to, and are lowercase like every variable. The
words `none` and `off` mean *no color* and are reserved. An undefined name is
an error.

A variable can hold a color (`primary = accent1 lighter 60%`, then
`box fill primary`); arithmetic on a color (`primary + 1`) is an error.

A variable can also hold a string (`typeface = "BIZ UDPゴシック"`). A
string is not a number and cannot be used in an expression. Strings serve the
template's settings ([spec.md](spec.md) §3.8); a string variable is not
accepted as the text of an object.

## Expressions

```
expr            ::= expr ( "+" | "-" ) expr
                   | expr ( "*" | "/" ) expr
                   | ( "-" | "+" ) expr
                   | "(" expr ")"
                   | "(" ( "fill" | "color" | "stroke" | "thickness" ) ")"
                   | NUMBER
                   | ID
                   | FUNC1 "(" expr ")"
                   | FUNC2 "(" expr "," expr ")"
                   | "dist" "(" position "," position ")"
                   | place2 "." ( "x" | "y" )
                   | object "." dotprop

dotprop         ::= numprop | "thickness" | dashprop | "fill" | "color" | "stroke"

FUNC1           ::= "abs" | "cos" | "int" | "sin" | "sqrt"
FUNC2           ::= "atan2" | "max" | "min"
```

`+`/`-` are left-associative and bind looser than `*`/`/`, which are
also left-associative; unary `-`/`+` bind tighter than either.

## Positions, places, and object references

```
position        ::= "(" position [ "," position ] ")"
                   | expr "," expr
                   | expr ( "above" | "below" ) position
                   | expr ( "left" | "right" ) "of" position
                   | expr "heading" ( edge "of" | expr "from" ) position
                   | expr edge "of" position
                   | expr ( "way" "between" | "between" | "of" "the" "way" "between" )
                       position "and" position
                   | expr "<" position "," position ">"
                   | place [ ( "+" | "-" ) [ "(" ] expr "," expr [ ")" ] ]

place           ::= edge "of" object
                   | place2

place2          ::= NTH "vertex" "of" object
                   | object [ "." edge ]

edge            ::= edge-name | "center" | "top" | "bottom" | "start" | "end"
                   | "right" | "left"

edge-name       ::= "n" | "ne" | "e" | "se" | "s" | "sw" | "w" | "nw"
                   | "north" | "east" | "south" | "west" | "c" | "t" | "bot"
                                                     (* each an ID; see below *)

object          ::= nth [ ( "of" | "in" ) object ]
                   | objectname

nth             ::= NTH [ "last" ] ( CLASSNAME | "[" "]" )
                   | "last" [ CLASSNAME | "[" "]" ]

objectname      ::= "this"
                   | PLACENAME { "." PLACENAME }
```

The `expr`-led alternatives of `position` are all tried first; if none
of them match, the parser backtracks and tries `"(" position ... ")"`
when the position starts with `(`, and `place [(+|-) (dx,dy)]` otherwise
(`Parser.parse_position()`). So a leading `(` can open an expression:
`((1 + 1) / 2, 0)` is the point (1, 0).

An `edge-name` is an `ID`, and a point only where an edge can stand:
after `.` (`A.ne`), before `of` (`ne of A`, `1 ne of A`), after `with`
(`with ne at P`), and after a `go` or `then` amount (`go 1 ne`, or
`go ne` with none). Elsewhere it is an ordinary name: after `w = 0.5`,
`A.w + (w, 0)` is the point half an inch right of `A`'s west edge. `x`
and `y` are coordinates only after `.` (`A.x`), and names elsewhere.

## Reserved words

The words below are reserved: they cannot be used as variable or macro
names. Written as one, a reserved word is an error that says so:
`'path' is a reserved word: a variable needs another name`.

| Word | Used for |
|---|---|
| `shape`, `image` | object classes |
| `include` | the include statement |
| `alt` | an attribute of `image` |
| `link` | an object attribute: where the object links to |
| `href` | a string attribute: where the string links to |
| `adjust`, `tip`, `rotate`, `flipH`, `flipV` | attributes of `shape` |
| `attach`, `path` | attributes of `line` and `arrow` |
| `wrap` | an object attribute: breaks its text at its width |
| `major`, `medium`, `large` | string attributes |
| `stroke` | the stroke attribute group, and the default line color |
| `theme` | builds a theme color from a slot name, `theme "accent1"` |
| `lighter`, `darker`, `transparent` | color modifiers |
| `none`, `off` | the *no color* value |

`mono` and `monospace` are reserved too, and used by no rule: pikslide
has no monospace text, which would need a font the theme doesn't name.
Each is an error that says it isn't supported, wherever it's written, so
it can come back later, doing what it says, without breaking a diagram.

`bullet`, `number`, `level` and the kinds of the first two (`square`,
`check`, `paren`, `circled`, `alpha`, `roman`) are not reserved: they are
string attributes only among a string's own, right after it, and ordinary
names elsewhere (`number = 3`). A bare length can follow a line's strings
(`line "a" gap`), so right after those `number` alone is a variable.

Semantic constraints the grammar cannot express (each is an error):

- a statement in an included file that is not an `include-item`;
- `alt` on anything other than an `image`;
- `adjust`, `tip`, `rotate`, `flipH` or `flipV` on anything other than a
  `shape`, a `handle-name` the preset doesn't have, a negative named
  handle, and `%` on a value given by the preset's own name; `tip` on a
  preset that isn't a callout with a tip or a leader line
  ([spec.md](spec.md) §3.4);
- a second `at` or `link` on one object;
- `link` on a `move` or on a `text` with no strings, and a `link` or an
  `href` whose target is empty, or starts with `#` but is no slide
  ([spec.md](spec.md) §3.9);
- both `ljust` and `rjust` on one object;
- both `top` and `bottom` on one object, and either on an object with no
  text inside it (a line, an image, a block, a `dot`, a `move`), with
  `vertical` or with an `above` or `below` string;
- `aligned` on anything but a `line`, an `arrow` or a `move` of one
  segment;
- a second `color` or `href` on one string;
- a second `bullet` or `number` on one string, a `level` that isn't a
  whole number from 1 to 5, and either on a string of an object with no
  text inside it (a line, an image), or of one with `vertical` or with an
  `above` or `below` string;
- `radius` or `diameter` on an `oval`, whose radius is half its shorter
  side;
- `stroke` on an object that draws no line (`text`, `image`, `move`, a
  `[ … ]` block), and an empty `stroke`;
- arithmetic on a color (`primary + 1`);
- `transparent` outside 0% to 100%, and a transparent color, one a variable
  holds too, on anything but a fill;
- a `preset-name` that is not a known OOXML preset geometry;
- a `theme` string that names no known slot;
- an unknown color name;
- `attach` on anything other than a `line` or an `arrow`, an attached
  line with neither end on an object, and `path` without `attach`;
- `wrap` on an object with no text inside it (a line, an image, a block, a
  `dot`, a `move`), on a `text` with no width, or with `fit`, `vertical`
  or an `above` or `below` string;
- assigning to `layout` outside a settings file ([spec.md](spec.md) §3.8).

A name that merely looks like a theme slot but is not one (`accent7`) is an
ordinary name and fails as an undefined variable.

## Meaning of the constructs

This summarizes what the layout stage (`src/pikslide/pik/layout.py`) does
— a deliberately narrower approximation than a full CAD-style layout
engine, covering common diagrams well rather than every case; see that
module's own docstring for exactly what it does and doesn't reproduce —
and is not exhaustive.

**Placement.** There is a *current direction* (initially `right`). Each
object is placed so that its entry edge — the edge opposite the current
direction — meets the previous object's exit point. A bare `direction`
statement changes the direction, and so does a line's last move
(`arrow down`) and a bare `arc`'s turn. `at position` and
`with edge at position` override chaining; `from`/`to`/`then`/`go` shape a
line's path; `same` copies size and style from the previous object of the
same class (or from the one named by `same as`).
Objects are addressed by label (`Web`), by ordinal (`2nd box`, `last box`),
or through a block (`Outer.Inner`), and points on them by edge (`Web.ne`,
`start of last line`).

**Object classes.** Default sizes come from built-in variables, in inches.

| Class | Default size | Notes |
|---|---|---|
| `box` | `boxwid` × `boxht` (0.75 × 0.5) | corner radius `boxrad` (0) |
| `circle` | diameter `2 × circlerad` (0.5) | `width`/`height`/`radius`/`diameter` all keep it round |
| `ellipse` | `ellipsewid` × `ellipseht` (0.75 × 0.5) | |
| `oval` | `ovalwid` × `ovalht` (1 × 0.5) | a pill: a box whose ends are half circles, its corner radius half its shorter side |
| `diamond` | `diamondwid` × `diamondht` (1 × 0.75) | |
| `cylinder` | `cylwid` × `cylht` (0.75 × 0.5) | end radius `cylrad` |
| `file` | `filewid` × `fileht` (0.5 × 0.75) | corner radius `filerad` |
| `dot` | radius `dotrad` (0.015) | filled; like a circle, `width`/`height`/`radius`/`diameter` all keep it round |
| `text` | 0 × 0 | sized by its strings |
| `line`, `spline` | `linewid` × `lineht` (0.5 × 0.5) | a spline: a smooth curve through each point of its path, as PowerPoint's Curve draws one |
| `arrow` | as `line` | with a right arrowhead |
| `move` | `movewid` × `lineht` | draws nothing |
| `arc` | `arcrad` (0.25) | one curve, no `then`: alone, `arcrad` ahead and as far to the side; between two points, bowed out a quarter of their distance |
| `[ … ]` | its contents' bounding box | a block with its own name scope |
| `"text"` | 0 × 0 | shorthand for a `text` object |

**Lines are geometry.** `line`, `arrow`, `spline` and `arc` are drawn at
fixed coordinates, and are not attached to the objects they touch unless
asked: `attach` writes a line or an arrow as a connector whose ends are
attached to the objects they lie on (see [spec.md](spec.md) §3.2).

**Attributes.** `width`/`height`/`radius`/`diameter` set a size (a
`relexpr` with `%` is a percentage of the current value); `fill` sets the
interior color, on a line only a closed one (`close`: on one that isn't,
it's an error); `stroke` sets the line or outline: its color, `thickness`,
`thick`/`thin` (scale it by 1.5/0.67), `solid` (reset thickness and
dashing), `invis` (hide it) and `dashed`/`dotted` with an optional length
(default `dashwid`); `ljust`/`rjust` align all of the object's strings
(see *Text*); `cw`/`ccw` set which way an arc turns (`ccw` by default); `<-`/`->`/`<->` add arrowheads,
and `start`/`end` set the kind and size of the one at that end, over them;
`fit` sizes the object to its text; `wrap` breaks its text into lines at
its width, and with no height given makes it as tall as they are
([spec.md](spec.md) §3.3); `chop` shortens a line's ends to the
objects it joins: to where it crosses a circle's or an ellipse's
outline, and to the compass point facing it on any other object
([spec.md](spec.md) §3.2); `attach` attaches a line's ends to the
objects they lie on, and `path` picks the form of its connector; `close` closes a path; `behind X` places
the object immediately below `X` in z-order.

**Text.** Each `STRING` is a line of text on the object. Its string
attributes place it (`center`, `above`, `below`), style it (`bold`,
`italic`), size it and color it. Size attributes select one of
three sizes: `small`, `medium` (the default), and `large` or `big`. Their
values are set by assigning to the words themselves, as `fill`, `color`
and `thickness` set theirs; the prelude gives `small = 9pt`,
`medium = 10.5pt` and `large = 12pt`. The last size on a string wins.
`color` colors that string only (`box "alert" color accent2 "details"`);
a string without one takes the object's text color, the `color` variable.
See [spec.md](spec.md) §3.3.

A string attribute belongs to the `STRING` right before it, and to no
other: to set the size of every string, give it to each one
(`"a" small "b" small`). An object may carry any number of strings; ones
not placed `above`/`below`/`center` are stacked evenly above and below its
center. `bullet` and `number` make a string the item of a list, with its
mark before it ([spec.md](spec.md) §3.3).

`ljust` and `rjust` are object attributes instead, applying to all of
the object's strings: `ljust` aligns them left, `margin` in from the
object's left side (a line's: from its left end), and on a `text` with
`at P` puts the text's left edge at P; `rjust` mirrors it. `top` and
`bottom`, on an object with text inside it, set them all at the top or
the bottom of its text area, not in its middle ([spec.md](spec.md)
§3.3). They are edges' names too, and an edge wherever one can stand:
after a dot, before `of` and after `with`.

`aligned`, on a line of one segment, turns all of its labels to its
direction, about each label's center, never upside down (between -90
and 90 degrees, so a vertical line's read upward). The labels are placed
as a level line's are, but in the line's own frame: `above` and `below`
on either side of it, `ljust` and `rjust` from its ends along it.

**Why some words are reserved and others aren't.** A word is reserved
exactly when the grammar needs it as a literal token somewhere — an object
class, a statement, an attribute, a string attribute, a modifier — regardless of
whether its *value* also comes from the prelude or a settings file.
`small`/`medium`/`large` are reserved because they are string attributes
(`"Label" large`), not because their values are prelude-supplied; the
same is true of `fill`/`color`/`stroke`/`thickness`, which are attribute
keywords and lvalues both. `margin`, by contrast, is an ordinary variable. An `edge-name`, `x`
and `y` are syntax only after a `.`, before `of`, after `with` or after
a `go` or `then` amount, so they aren't reserved either: the parser
reads them as points or coordinates there, and as names elsewhere. So are
`bullet` and `number`, `level` and their kinds, right after a string.
Names that are never used as syntax —
`vmargin`, `layout`, `typeface`, `lang`, `primary`, `accent1`, the CSS color
names, … — are ordinary `ID`s and are never reserved, however important
their value is.

**Variables.** `name = expr` (and `+=`, `-=`, `*=`, `/=`; dividing by zero
leaves the value unchanged) assigns a number, a color or a string. The
built-in variables above are ordinary variables and can be reassigned to
change every later default; they are defined by the prelude (see
[spec.md](spec.md) §3.7). For later objects, `fill` sets the default
interior color, `color` the default text color, `stroke` the default line
and outline color, `thickness` the default line thickness, `margin` the
space between text and an object's sides and `vmargin` that between text
and its top and bottom; and `small`, `medium` and `large` set the three text
sizes. pikchr's debugging statements, `print` and `assert`, aren't part of
pikslide.

## Acknowledgments

pikslide's grammar began as a port of pikchr's own (`pikchr.y`, by D.
Richard Hipp), itself a descendant of Brian Kernighan's `pic`: sequential,
relative placement of named objects, rather than absolute coordinates, is
`pic`'s idea, carried through pikchr into a full language that pikslide
then built its own design on top of. The port goes beyond syntax — default
sizes, chaining and edge geometry, precedence and associativity all trace
back to it — down to a handful of spots (the position grammar above, in
particular) where a hand-written recursive-descent parser has to resolve
with backtracking an ambiguity pikchr's own Lemon-generated LALR(1) parser
resolves with one-token lookahead. Where pikslide's own design calls for a
different answer, it has one; see [spec.md](spec.md) for why.
