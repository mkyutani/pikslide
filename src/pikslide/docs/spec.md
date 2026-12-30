# pikslide language specification — draft 0.1

Status: **draft for review.** v1 (§1) is fully implemented; every syntax
example here runs as shown (checked against `src/pikslide/pik/parser.py`).
The language itself is defined, in BNF, in [grammar.md](grammar.md). Like
the rest of `docs/`, this document is written in English; keywords are
English in any case.

## 1. What pikslide is

pikslide is a text language for drawing **diagrams that live inside Office
slides**. You don't write coordinates: you place objects one after another
in a direction, and refer to earlier objects by name. A diagram becomes
**native, editable PowerPoint objects**: shapes a person can select,
restyle and move after the fact. (pikslide's own design traces back
through two earlier languages; see Acknowledgments, §7.)

The target is one *diagram*, not a deck. Deck structure (titles, ordering,
body text) belongs to whatever assembles the deck. The command writes a
diagram as a one-slide deck, sized to it, or with a template on the
template's own slide, in its content area (§4); a tool that assembles a
deck draws it onto a slide of its own through the library (§6).

### Scope of v1

v1 covers theme colors and fonts (§3.3), an editable structure of shape
names, groups and z-order (§3.1), preset shapes (§3.4), images and icons
(§3.5), and links (§3.9).

Placement is sequential and relative: objects are placed one after another
and relative to one another. Humans and LLMs
both write pikslide, so the language is kept deterministic, unambiguous and
short to write, and errors point at exact positions (§5).

Where a diagram goes (which deck, slide and region, and which theme) is never
written in a `.pik`; see §4.

## 2. Design principles

- **Colors are a type of their own.** A color is not a number. It is an RGB
  value (a hex literal such as `0xff0000`) or a theme color (§3.3), and
  variables can hold colors. Color names such as `red` are not built into
  the language: they are ordinary variables defined by a prelude that is read
  first (§3.7), so a program can override them. An undefined name is an
  error. Arithmetic on a color (`primary + 1`) is an error too.
- **New words are reserved.** The words `shape`, `image`, `include`, `alt`,
  `link`, `href`, `wrap`, `theme`, `major`, `medium`, `large`, `lighter`, `darker`,
  `transparent`, `none` and `off` are ordinary reserved words: they cannot be used as variable or
  macro names. Names such as `accent1` are not among them; the prelude
  defines those as ordinary variables (§3.7). Nor are the names of points
  (`n`, `ne`, `c`, …) and `x` and `y`: each is a point or a coordinate
  only where one can stand (`A.ne`, `ne of A`, `A.x`), and an ordinary
  name elsewhere (`w = 0.5`). `bullet`, `number`, `level` and the kinds of
  mark (§3.3) are attributes only right after a string. A later version may reserve more words. A
  word it reserves may be one a diagram named a variable or a macro, but
  never a label: a label starts with a capital letter, and a reserved
  word never does. See [grammar.md](grammar.md), *Reserved words*.
- **Text size** is in points, not a percentage (§3.3).
- **File extension.** Source files use `.pik`, for the syntax-highlighting
  and editor support that extension already carries in the wild.

## 3. Features added in v1

### 3.1 Object identity: names, groups, z-order

Goal: the Selection Pane in PowerPoint reads like the source.

- **Shape name.** A label names the shape: `Web: box "Web"` produces a
  shape named `Web`. Unlabeled objects are named `<class> <n>`, where `n` is
  the object's ordinal among that class in its scope (the same ordinal a
  `2nd box` reference would address).
- **Each shape's name is its own.** A name an earlier object already has,
  such as the same label in two blocks, or `box 1` in each, moves on to
  `<name>-2`, `-3`, …, the first that no object has. A label can't have a
  `-`, so the name it moves on to is never one. Only drawn objects count,
  not a block's own label, a `move`'s, a place's or a string-less
  `text`'s. The name an object
  moves on to is its name everywhere a name is given: in the warnings, in
  `--check`'s object list (§5), and on the slide. Drawn onto a slide that
  already has a shape of that name (§6), a shape moves on the same way;
  the shapes whose names are free keep them first, so a diagram's own
  `Start-2` stays that when its `Start` moves on to `Start-3`.
- **Z-order** follows source order. `behind X` is honoured: the object is
  placed immediately below `X`.
- **Blocks are flattened, unless grouped.** A `[ ... ]` block is a grouping
  construct in the *source*: its objects become ordinary, individually
  selectable shapes, each keeping its own name, and the block's own label
  has no shape of its own. With **`group`**, the block is written as a
  PowerPoint group of them instead, so that a person moves them together
  (a BPMN gateway's diamond, marker and label, say). The group is named as
  a drawn object is: its label, or `block <n>`. Its frame is its objects'
  own (`chOff` and `chExt` as its `off` and `ext`), so nothing in it is
  moved or scaled: the slide is the same, pixel for pixel, with or without
  it (checked). A person resizing the group in PowerPoint scales what is
  in it, as PowerPoint does any group's. A line attaches to an object in
  a group as to any other. `group` on anything but a block is an error.

  ```pikslide
  Gw: [ G: diamond wid 0.5 ht 0.5; shape mathMultiply wid 0.2 ht 0.2 fill black stroke invis at G ] group
  ```
- **Line labels.** A PowerPoint line cannot hold text, so a line's strings
  become text boxes named `<line name> text <k>`, after the name the line
  has on the slide.
- `stroke invis` objects are still emitted (no outline, and no fill unless
  given one): they are legitimate text anchors.
- **A `text` with no strings draws nothing.** It is laid out and can be
  referred to, as a `move` can, but an empty, invisible shape would only
  clutter the Selection Pane: a macro's optional label left out, say.
  Nothing attaches to it.
- **Text color and line color are separate.** `color` is a string attribute:
  `box "alert" color accent2 "details"` colors `"alert"` only; a string
  without one takes the `color` variable (prelude: `text1`, the theme's
  text color). The line or outline is set with `stroke`, which groups all
  of its attributes:
  `stroke [COLOR] [thickness T | thick | thin | solid | invis | dashed [L] |
  dotted [L] …]`, color first. Its default color is the `stroke` variable
  (prelude: `text1`). Outside `stroke`, `thickness`, `thick`, `thin`,
  `solid`, `invis`, `dashed` and `dotted` are errors, and so is `stroke`
  on an object that draws no line (`text`, `image`, `move`, a `[ … ]`
  block) or with nothing after it. `A.color` is an object's text color,
  `A.stroke` its line color.
- **`dot`** has no rule of its own: `fill` paints it, and its default fill
  is its line color. In all else it is a small circle: `width`, `height`,
  `radius` and `diameter` each set its size, and its edge points are on
  its outline, as a circle's are (pikchr's are all at its center), so a
  line attaches to them (§3.2). After a line, then, a dot follows the
  line's end, as any object does; a dot meant to mark a point is placed
  `at` it: `dot at last line.end`.
- **`ljust` / `rjust` are object attributes**, for all of the object's
  strings at once; giving both is an error. `rjust` mirrors `ljust`:

  | Object | `ljust` |
  |---|---|
  | `text` with `at P` | the text's frame has its left edge at P |
  | closed shapes (box, circle, …) | the strings align left, `margin` in from the left side |
  | lines and arrows | the labels start `margin` in from the line's left end |

  Without either, a line's labels are centered on the line.
- **`aligned`** turns a straight line's labels to its direction, as
  pikchr's does: each label's text box is turned about its center to the
  line's angle, never upside down (between -90 and 90 degrees), and
  placed in the line's own frame, `above` and `below` on either side of
  it, `ljust` and `rjust` from its ends along it. It is valid on a
  `line`, an `arrow` or a `move` of one segment, an error on anything
  else; a bent line, an arc or a spline has no one direction to turn to.
  The overlap warnings (§5) take the labels as turned.

### 3.2 Lines and arrows

`line`, `arrow`, `spline` and `arc` are *lines drawn with fixed geometry*.
They are emitted as plain PowerPoint lines (a two-point path as a line, a
longer path as a freeform, an arc as a freeform with one curve: pikchr's
quadratic Bézier, written as the cubic one PowerPoint's own curves use),
with `stroke`'s `dashed`, `dotted`, `thick`, `thin` and the arrowheads
`<-`, `->`, `<->` mapped to dash style, weight and arrowheads.

**A spline is a curve** through each point of its path, drawn as
PowerPoint's Curve draws one: a freeform of cubic Béziers, a person can
move each point (Edit Points), and its arrowheads point along its ends.
Each point's control points lie along the line through the points
before and after it, a sixth of their distance from it; at the start, a
sixth of the way to the next point, and at the end five twenty-fourths
of the way to the one before, as PowerPoint puts them (checked against
the curves it built through 15 paths, its points all Auto Points). A
closed spline goes on round its start as through any other point. Its
box and the overlap warnings follow the curve; its points, `.start`,
`.end` and `--check`'s, are the ones it passes through. A spline of two
points is a straight line, as PowerPoint draws one.

**`chop`** ends a line at the outline of a circle or an ellipse where
the line crosses it. On any other object, a box, an oval, a diamond, a
cylinder, a file, a preset shape too, it ends the line at the compass
point facing it (`.n`, `.ne`, …): a place a diagram can name, `A.ne`,
though not always where the line crosses the outline. An oval's compass
points are a box's with half its shorter side for a corner radius, as
pikchr's are: its `.ne` is on its rounded end. A
line that should end on such an outline attaches to it (`attach`,
below), at a connection site its preset puts there.

**A closed line is filled** (`close`), as any closed shape is: by its
`fill`, or the `fill` variable's color, a spline along its curve. An
open line never is, and `fill` written on one, or on an arc, which
can't be closed, is an error, not a word accepted and ignored: a diagram
written with one would look as if it worked.

**Arrowheads.** `->`, `<-` and `<->` put a filled triangle at a line's
end, its start, or both. `start KIND` and `end KIND` set the one at that
end, whatever the arrows say and wherever they're written: `triangle`,
`open` (a V: OOXML's `arrow`), `stealth`, `diamond`, `oval` or `none`.
`small` or `large` after it sizes it (OOXML's `sm` or `lg`, for its width
and its length alike; medium otherwise). They are PowerPoint's own line
ends, sized to the line's thickness: a `diamond` or an `oval` is centered
on the end, the others have their tip there (checked). They are valid on
a `line`, an `arrow`, a `spline` and an `arc`.

```pikslide
line from A.e to B.w start diamond end open large
```

A hollow triangle or circle, as on BPMN's message flow, is no line end in
OOXML: it is a shape drawn over the line, turned along it with `rotate`
and `atan2`.

They are **not attached to shapes**, even when an endpoint lies exactly on
a shape's edge: moving a box in PowerPoint leaves the line where it was.
Nothing makes a line a link because of where one of its ends happens to
fall.

**`attach`** asks for it: a `line` or an `arrow` with `attach` is written
as a PowerPoint connector whose ends are attached to the objects they lie
on, so that they follow those objects when a person moves them. pikslide
still lays the line out and routes it: the connector is how the line is
written, not a hand-off of layout to PowerPoint, and the slide looks the
same with or without `attach`.

```pikslide
A: box "A"
B: box "B" at A + (1.5, 0)
arrow from A.e to B.w attach
```

- An end attaches at a **connection site**: a preset's own (ECMA-376's
  `cxnLst`: a rectangle's four, at the middles of its sides; an
  ellipse's eight, at its compass points), a picture's four, a text
  object's frame's four. It attaches only if it lies on one, within
  0.01in. It is never moved onto the nearest one: that would change the
  drawing, and an end attached off its site jumps onto it the first time
  the shape is moved.
- It attaches to the object its `from` or `to` names; otherwise to the
  one object with a site there, found once the whole diagram is laid
  out (in `A: box; arrow attach; B: box`, `B` is placed after the arrow).
- An end that can't attach is a warning, naming the line, the end and
  why, and stays unattached: one on an object but on none of its sites
  (the warning names the nearest site, `A.n`), one on a point, a move, a
  line or a text with no strings, which have none, and one on two objects' sites with neither
  named (adjacent boxes). An unnamed end counts as on an object when it
  is on its outline, not merely inside it. A line with neither end on an
  object is an error, as is `attach` on anything but a line or an arrow.
- `path` picks the connector's form. `path straight`, the default, is
  the line as drawn, a straight connector; a path of more than one
  segment can't be one, and is written as drawn, unattached, with a
  warning.
- `path elbow` is an elbow connector: between two points, pikslide
  routes it at right angles from the sites they're on, as PowerPoint's
  own elbow connector routes itself when a shape moves (`pik/elbow.py`;
  checked against 736 routes PowerPoint wrote), so that nothing jumps
  the first time a person moves a shape. A path that already turns at
  right angles, with `then`, is written as it stands. A path with a
  slanted segment, or more than four bends, is written as drawn,
  unattached, with a warning. The route is chosen as the line is laid
  out, so what refers to the line later finds it routed: an end's site
  is on the object its `from` or `to` names, or on one laid out before
  the line; an end on one placed after it is taken to meet it head on.
- `path curved` is a curved connector: routed as `path elbow` is, and
  drawn as PowerPoint draws one along that route, through the middle of
  each segment but the first and last (curvedConnector2..5). The
  overlap warnings and the line's box follow the curve; `--check` gives
  the route's points.
- A labeled line attaches, but its labels, separate text boxes (§3.1),
  don't follow it.
- Attachment doesn't show in a PNG, so the warnings are the only sign of
  an end that didn't attach, and `--check`'s object list gives the object
  each attached end is on. They aren't stand-ins (§5): the slide shows
  what the deck will show, and `--strict` leaves them warnings.
- LibreOffice (`--renderer libreoffice`) attaches a connector's ends again
  as it opens the deck, by its own numbering of a shape's sites: a
  cylinder's (`can`) differs from PowerPoint's, so a line attached to a
  cylinder comes out wrong there, though right in PowerPoint.

### 3.3 Theme colors and fonts

Colors can refer to a **theme color** instead of an RGB value, so the
diagram follows whatever theme the slide uses. The language has one word for
this, `theme`, which takes the name of a slot in the theme: `theme "accent1"`.
The usual slot names are defined for you as variables (§3.7), so programs
write:

```pikslide
box "Primary"  fill accent1
box "Soft"     fill accent1 lighter 40%
box "Outline"  fill bg1 stroke text1
```

- **`theme "slot"`.** The string is an OOXML `schemeClr` value (`accent1`–
  `accent6`, `tx1`, `tx2`, `bg1`, `bg2`, `dk1`, `lt1`, `dk2`, `lt2`, `hlink`,
  `folHlink`). A value the tool does not know is an error that lists the ones
  it knows. The language does not fix the list of slots: a PowerPoint version
  that adds one needs only a new definition (`dk3 = theme "dk3"`), not a
  language change.
- **Names come from the prelude.** `accent1`–`accent6`, `text1`, `text2`,
  `bg1`, `bg2`, `hlink` and `hlinkfollowed` are ordinary variables the prelude
  defines (`text1 = theme "tx1"`, `hlink = theme "hlink"`). They can be
  overridden, and more can be added.
- **Modifiers** `lighter N%` / `darker N%` apply to any color: a theme
  color, a hex color, or a variable holding one. They follow the PowerPoint
  palette ("Lighter 40%" = `lumMod 60 / lumOff 40`; "Darker 25%" =
  `lumMod 75`); on an RGB color they are emitted as the same transforms on
  `srgbClr`.
- **`transparent N%`** makes a fill show what is under it, from 0% (opaque)
  to 100% (it can't be seen): PowerPoint's own Transparency, emitted as
  `alpha`. It goes on any color, before or after a `lighter` or `darker`
  (`fill accent2 lighter 40% transparent 30%`), and a variable can hold
  the result. Where fills overlap, each is blended with those under it,
  and so are the faces of a preset shape that lie on others. It is only
  for a fill: on a `stroke`, a string's `color`, or the variables `stroke`
  and `color`, it is an error, from a variable too. The outline and the
  text stay opaque, and the overlap warnings are as for any fill.
- Emitted as `schemeClr`, **never** as resolved RGB, so swapping the theme
  restyles the diagram. RGB (`0xRRGGBB`) and the CSS color names (from the
  prelude, §3.7) remain available.
- **Colors are a type of their own** (§2). A variable can hold one, so a
  house style is plain variables: `primary = accent1 lighter 60%`, then
  `box fill primary`. A color is not a number: `primary + 1` is an error.
- **Fonts.** Text uses the theme's minor font (Latin `+mn-lt`, East Asian
  `+mn-ea`), not a hard-coded family. A new string attribute `major` selects the
  heading font (`+mj-lt` / `+mj-ea`). A specific family is set with the
  string variable `typeface` (`typeface = "BIZ UDPゴシック"`), normally in the
  template's settings file (§3.8); the prelude gives it the empty string,
  which means the theme's font. This is the point that matters for Japanese:
  the deck's theme decides the CJK face.
- **Size.** PowerPoint needs points, not a percentage of the viewer's own
  font. pikslide has three sizes: `small` = 9 pt, `medium` = 10.5 pt (the
  default, so no flag is needed), and `large` or `big` = 12 pt (`big` is a
  synonym for `large`). Like `fill`, `color`, `stroke` and `thickness`, the words
  themselves can be assigned to set their values; the prelude (§3.7) has
  `small = 9pt`, `medium = 10.5pt`, `large = 12pt`. Assign to them to
  change the sizes, or set them in the template's settings file (§3.8). If
  a string carries more than one size attribute, the last one wins. `fit` sizing
  measures with the size in effect.

**Where the theme comes from.** The tool reads it from the template named
on the command line; the language never names a theme file.

1. `--template FILE` (`.pptx` or `.potx`): the theme of the master that owns
   the slide layout named by `--layout` or its settings file's `layout`
   (§3.8), or of its first master when there is none.
2. Otherwise the built-in Office theme, with a warning that colors and
   fonts are stand-ins.

Facts this rests on (checked): a valid theme always defines all 12 color
slots (`dk1 lt1 dk2 lt2 accent1`–`6 hlink folHlink`) and both the major and
minor font, so **a valid slot name is never undefined**. What can go wrong
is only (a) no theme was supplied → rule 2; (b) a name is not defined, e.g.
`accent7` → an ordinary undefined-variable error, with a "did you mean
`accent1`?" hint; (c) `theme "accent7"` names no slot → an error that lists
the slots the tool knows.

Colors and fonts are both emitted as symbolic references (`schemeClr`,
`+mn-lt`/`+mj-lt`, …), never resolved here, so no theme file's *content*
needs reading for either to be drawn correctly (only `fit` reads the
theme's font names, to measure with, below): PowerPoint itself resolves
the reference once the diagram sits inside a `--template`'s own theme
(rule 1), or inside a real deck its shapes are copied into. Writing is
the one place a `.potx` needs touching directly: python-pptx refuses one
as-is (it raises `ValueError`, checked), so a `.potx` used as a
`--template` base is first normalized to a presentation content type and
stripped of its sample slides.

**What `fit` measures with.** `fit` sizes an object to its text as the
deck will actually draw it, so it measures with the same fonts: the
object's `typeface` if set, otherwise the theme's body font (its heading
font for `major`). The theme is the one the slide is made in — the
`--template` master that owns the slide layout (§3.8), or the built-in
Office theme. As in PowerPoint, East Asian characters (kana, CJK
ideographs, Hangul, full-width forms) use the theme's East Asian font and
all others its Latin one; an empty East Asian font means the theme's
choice for the script of the text's language (below): `Jpan` for
Japanese, `Hang` for Korean, `Hans` and `Hant` for simplified and
traditional Chinese. `bold` and `italic` use those faces.

It sets the text as PowerPoint does (checked): each character as far as
its font advances it, with no ligatures (`ffi` is three letters); Latin
text kerned only from the deck's kerning size up, the `kern` of its text
style (12 pt in the built-in template; a `--template`'s own), so the
default 10.5 pt text is not kerned; set vertically, each East Asian
character in its vertical form, as far as the font advances that. It
reads all this from the font itself, so it measures the same on every
platform, and `--renderer direct` draws each character where it set it.
Text that changes with its neighbours (right to left, or with combining
marks, as Arabic, Hebrew, the Indic scripts and Thai) is set by Pillow
instead.

- **Fonts are found by name** among the fonts installed on the machine,
  including a localized name such as `游ゴシック`. Under WSL the Windows
  fonts are searched too, since PowerPoint draws with those. On Windows and
  under WSL, so are the cloud fonts Office downloads for the documents that
  use them (`%LOCALAPPDATA%\Microsoft\FontCache\4\CloudFonts`), which
  PowerPoint draws with as it does with installed ones. The names are
  read from the font files once and cached (`~/.cache/pikslide/fonts.json`).
- **A font that is not installed** is measured with a substitute, with a
  warning naming it; the object may then come out too wide or too narrow.
  `pikslide --install-font SOURCE` installs one, from a font file
  (`.ttf`, `.otf`, `.ttc`), a directory or zip of them, or a URL of a font
  or a zip, in the user's font directory (`~/.local/share/fonts` on Linux
  and WSL, `~/Library/Fonts` on macOS, pikslide's own
  `%LOCALAPPDATA%\pikslide\fonts` on Windows), where it is found by name
  like any other: it prints the family names to write in `typeface`. It
  is for `fit` and `--renderer direct`: PowerPoint on Windows draws only
  with fonts installed in Windows, which is the user's to do, and on
  Windows and WSL it says so. pikslide fetches what it is told to and
  ships no font: a font's license is its user's to see to.
- **A font PowerPoint doesn't draw with**, on Windows one `--install-font`
  put in pikslide's own directory, under WSL one in WSL's own font
  directories rather than Windows' (a family named the same in both is
  told apart by name: Windows' BIZ UD明朝 is `BIZ UD明朝 Medium`), is
  measured all the same, with a warning: PowerPoint draws another font in
  its place.
- **A font with no glyphs for some of the text set in it** (Arial, for
  Japanese) is a warning naming the objects: PowerPoint draws those
  characters in another font, which `fit` can't measure, and
  `--renderer direct` draws them as boxes.
- **Text containing East Asian characters is marked with its language**
  (`lang`), as PowerPoint marks text typed in it, by its script: text with
  Hangul is Korean (`ko-KR`), text with kana Japanese (`ja-JP`), and other
  East Asian text — Han alone, say — is in the language of the string
  variable `lang`: `ja-JP` unless a program or a template's settings file
  (§3.8) sets another, such as `lang = "zh-CN"` (`zh-TW` for traditional
  Chinese, `ko-KR`). It must be a Chinese, Japanese or Korean language
  tag. As with `typeface`, an object's text is in the `lang` that stood
  when the object was written. PowerPoint sets the text in the theme's
  East Asian font for that language's script, and `fit` and
  `--renderer direct` take the same; unmarked, PowerPoint would draw it in
  its own default font instead of the theme's, which is not the font
  `fit` measured with.

**Vertical text.** `vertical` sets an object's text vertically, as
PowerPoint's East Asian vertical text (縦書き, `eaVert`): each string is a
column, the first on the right, and the columns are centered across the
object as a whole. East Asian characters stand upright, in their vertical
forms (、。ー), and others are turned a quarter clockwise. A string is
centered along its column, `ljust` to the top and `rjust` to the bottom.
A column is a line wide, 1.2 times the size, and as long as its
characters' vertical advances; `fit` sizes an object to that, and in a
fixed-size object a column longer than the text area's height (less
`vmargin` at the top and bottom) wraps to the next, with a warning, as
Japanese line breaking allows (a 、 or a ー never starts a column). It is
valid on an object with text in it (not a line or an image), and `above`
and `below` don't apply to it.

```pikslide
Lane: box "店頭" bold vertical wid 0.4 ht 2
```

**Space around the text.** `margin` (prelude: `0.1`, inches) is the
space between an object's text and its left and right sides: the text
frame's side insets, so justified text (`ljust`, `rjust`) stops that far
from the outline, and a line's `ljust`/`rjust` labels start that far
from its end (§3.1). `vmargin` (prelude: `0.05`) is the space between the
text and the object's top and bottom: the top and bottom insets. The
prelude's values are PowerPoint's own default insets; a `--template`
whose default shape sets its own replaces them (§3.8). `fit` makes an
object as wide as its widest line plus `margin` on each side, and as
tall as its lines plus `vmargin` above and below. Like the text sizes,
each object uses the values in effect where it is written.

**Line height.** PowerPoint sets the lines of a paragraph 1.2 times the
text size apart at single spacing, whatever the font (checked with Latin
and Japanese fonts, from 9 to 18 pt). That is the line height `fit`
measures with, and every paragraph pikslide writes has single spacing
set explicitly, so a template's own default spacing can't change it.

**The text area.** PowerPoint sets an object's text not in its whole
box but in its shape's *text rectangle*, which each preset geometry
defines (`<a:rect>`, ECMA-376): a box's is the whole box; a rounded box,
an oval too, is inset by about 0.3 of its corner radius at each side; a
circle or ellipse's is its inscribed rectangle, √2 smaller each way; a
diamond's is the middle half of its width and height. A preset shape
(§3.4) has its own: `flowChartInputOutput` leaves out a fifth of the
width at each slanted end, and an arrow's leaves out most of its head.
The text area is that rectangle less `margin` on each side.

- `fit` makes a preset shape just big enough for its text rectangle to
  hold the text (a parallelogram 5/3 as wide as a box; a flowchart
  decision twice as wide and twice as tall). A circle or an ellipse is
  made √2 times bigger each way, a diamond twice, and an oval as its
  rounded corners need, as its preset is:
  so an object of the same size without `fit` (`same as`, `width A.wid`)
  holds the same text too.
- An object with a size of its own and neither `fit` nor `wrap` wraps a string wider than
  its text area. That is a **warning**, naming the object and both
  widths, so wrapped text is never silent; a one-character string cannot
  wrap and is exempt.

**Text at the top or the bottom.** An object's strings are set, as one
block, in the middle of its text area's height. `top` sets them at its
top, `vmargin` below that of the text rectangle, and `bottom` at its
bottom, as PowerPoint's own anchor does (`a:bodyPr/@anchor`).

```pikslide
Plan: box "Plan" bold "Scope and dates" top ljust width 1.8 height 1.2
Zone: box "Internal network" bottom width 4 height 2
```

- They are object attributes, for all of its strings, and go with `ljust`
  or `rjust`, which align the strings across, and with `wrap`.
- The text area is the shape's own, so a diamond's `top` is a quarter of
  its height down, not at its upper corner. It turns with a turned shape.
- Text taller than the area runs out of it at the other end (in the
  middle, at both).
- An object sized to its text (`fit`) has no room to spare, and they
  change nothing, unless its shape gives it some: a circle is as tall as
  its text is wide.
- It is an error to give both, or either with `vertical` or with an
  `above` or `below` string, which is placed from the object's center;
  or on an object with no text inside it: a line, an image, a block, a
  `dot` or a `move`.

**Wrapped text.** `wrap` breaks an object's strings into lines where they
reach its width: a text of a given width, as tall as its lines.

```pikslide
text "Heading" bold "A long body, broken into lines where it reaches the width." ljust wrap width 2
```

- The width is the `width` written, or the class's default. A `text` has
  none, so `wrap` without a `width` is an error there.
- With no `height` written, nor copied by `same`, the object is just tall
  enough for its text area to hold the lines. With one, it keeps that
  height, and lines taller than the text area are a **warning**. A circle
  is as tall as it is wide, so its height is always given.
- The lines break where PowerPoint breaks them, measured with the fonts
  `fit` measures with: after a space or a hyphen, or between East Asian
  characters as Japanese line breaking allows, a 、 or a 。 that ends a
  line hanging past it where there is no room for it. Where PowerPoint
  draws another font, it may break them elsewhere, and need a line more
  or less.
- Each string is a paragraph, with its own attributes, and `ljust` and
  `rjust` align them all, as without `wrap`. That the text wraps is no
  warning: it's meant.
- It goes on an object with text inside it, not on a line, an image, a
  block, a `dot` or a `move`; and not with `fit`, `vertical` or an
  `above` or `below` string. Each is an error.

**Lists.** `bullet` or `number` after a string makes it the item of a
list, with PowerPoint's own bullet or automatic number (`a:buChar`,
`a:buAutoNum`): in PowerPoint its mark can be changed, its level moved,
and items added.

```pikslide
box "This term" bold \
    "Answer existing customers first, and sooner" bullet \
    "One desk for every question" bullet level 2 \
    "Look for new ones in the second half" bullet \
    ljust wrap width 3
```

| Written | Mark |
|---|---|
| `bullet` | ● |
| `bullet circle`, `bullet square`, `bullet box` | ○, ■, □ |
| `bullet diamond`, `bullet arrow`, `bullet check` | ❖, ➢, ✓ |
| `number`, `number paren` | 1., 1) |
| `number circled` | ①, up to 20; a plain number from 21 on |
| `number alpha`, `number roman` | a., i. |

- They are string attributes, so a heading among the items goes without.
  The marks are in the text's color. The bullets are Wingdings' own, those
  of PowerPoint's menu but for the round and square ones, which there are
  small, low or shadowed. ○ and □ are 70% of the text's size, the others
  80%. Numbers are in the text's size and the theme's heading font, as
  PowerPoint sets them, or in the `typeface` if one is set.
- **The indent** hangs: a line that wraps starts under the text, not under
  the mark. The text is 0.95 of its size from a bullet's left, and 1.29
  from a number's, which holds two digits: closer than PowerPoint's own
  buttons set it (13.5 and 18 pt, for text up to 12 pt).
  A number too wide for it has its text right after it.
- **`level N`**, 1 to 5, after the mark's kind, sets the item below the
  last one before it on a shallower level: its mark goes under that item's
  text. With none, or a level left out between them, each level is a
  bullet's indent. That is less than PowerPoint's own 36 pt a level. The
  mark stays the one written.
- **Numbers** are counted by PowerPoint, in an object at a time. The count
  goes on past items of a deeper level, and starts again after anything
  else: a string with no mark, a bullet, another kind of number or an
  item of a shallower level. A string with no text has no mark, and isn't
  counted.
- `fit`, `wrap` and the overflow warnings take the indent into account.
- With no `ljust`, each item is set by its own length and the marks don't
  line up: a **warning**.
- The template's own bullets are neither read nor applied, and a string
  with no mark is written as having none.
- It is an error on a string of an object with no text inside it (a line,
  an image), with `vertical`, and with an `above` or `below` string.
- `--renderer direct` draws a stand-in for a bullet where its font,
  Wingdings, isn't installed. That is no warning: PowerPoint has it.

### 3.4 Preset shapes: `shape`

One new class keyword instead of ~180 reserved words:

```pikslide
shape chevron "Step 1" fit
shape roundRect "Card" fill accent2
shape wedgeRectCallout "Note" fit
```

- The name is an OOXML preset geometry (`prstGeom prst=…`, ECMA-376
  `ST_ShapeType`), matched case-insensitively. Unknown names are an error that
  lists the nearest matches.
- Behaves like `box`: default size `boxwid × boxht`; `width`, `height`, `fit`,
  `at`, `with`, `same`, text, `fill`, `stroke` all work.
  Edge names (`.n`, `.ne`, …) and `chop` refer to the **bounding rectangle**.
  Its text goes in the preset's own text rectangle, which `fit` and the
  overflow warning follow (§3.3).
- **Handles.** A preset is drawn at its default geometry unless `adjust` or
  `tip` sets its handles (the yellow ones in PowerPoint):

  ```pikslide
  shape rightArrow "Next" adjust head.length 0.15 adjust shaft.width 40%
  shape wedgeRectCallout "Slow here" tip at DB.n
  shape bentArrow adjust adj1 30000
  ```

  - `adjust NAME VALUE` with a name pikslide gives the handle takes a
    length, or a `%` of the side it runs along. Block arrows (`rightArrow`,
    `leftArrow`, `upArrow`, `downArrow`, `leftRightArrow`, `upDownArrow`,
    `notchedRightArrow`, `stripedRightArrow`) have `shaft.width` and
    `head.length`; `homePlate` and `chevron` have `head.length`. A handle
    longer than the preset draws it is a warning.
  - `adjust NAME VALUE` with one of the preset's own adjust values (`adj`,
    `adj1`, …, as `--help NAME` lists them) takes the value as OOXML
    writes it: 100000 for 1, an angle in 60000ths of a degree. What it
    measures differs from preset to preset, and from handle to handle.
  - `tip at POSITION` points a callout at a point, and pikslide works out
    the adjust values. On a callout with a tip (`wedgeRectCallout`,
    `wedgeRoundRectCallout`, `wedgeEllipseCallout`, `cloudCallout`), the
    tip goes there. On one with a leader line (`callout1`–`3`, and their
    `border`, `accent` and `accentBorder` kinds), the line ends there, and
    leaves the side of the box facing it, at the point nearest it; with
    bends, it runs out from that side, then along it. An accent bar is
    upright at the line's start, so an accent callout's line leaves its
    left or right side.
  - The values are relative to the shape, so they keep pointing at the
    same place when a block moves the shape with the point; `same as`
    copies them to the same preset. `fit` and the overflow warning use
    them.
  - `rad` sets a `box`'s or `roundRect`'s corner, as before.
- **Turning and mirroring.** `rotate DEGREES` turns a preset shape
  clockwise about its center, and `flipH` and `flipV` mirror it left to
  right and top to bottom in its box, as PowerPoint's rotation and flips
  do (a flip first, then the turn); its text turns with it:

  ```pikslide
  shape triangle wid 0.3 ht 0.22 rotate -90   # ◀
  shape bentArrow flipH                        # bends to the left
  ```

  `wid` and `ht` size the shape unturned, as PowerPoint's size boxes do.
  Its box is the one it is drawn in, turned: the edge names, where it goes,
  `A.wid` and `A.ht`, and `--check`'s place for it (a shape turned 90°
  has its width and height swapped). `tip at` points a turned callout
  there, an attached line ends on its turned connection sites, and the
  overlap warnings follow it. `same as` copies the turn, and the size
  unturned.
- Existing classes map onto presets as follows:

  | Class | PowerPoint |
  |---|---|
  | `box` | `rect` (`roundRect` when `rad > 0`) |
  | `circle`, `ellipse`, `dot` | `ellipse` |
  | `oval` | `roundRect`, its corner radius half its shorter side: a pill |
  | `diamond` | `diamond` |
  | `cylinder` | `can` |
  | `file` | `foldedCorner` (a page with a corner folded down) |
  | `text` | text box (no fill, no outline) |

### 3.5 Images and icons: `image`

```pikslide
Logo: image "logo.png" width 0.6in
      image "icons/db.svg" height 0.4in alt "Database"   # an SVG icon
```

- A new class. The string is a **path relative to the
  source file**, and kept in its directory as an `include`'s is (§3.6):
  an absolute path, or one that escapes, is an error.
- Size: `width` and/or `height` given → the missing one follows the aspect
  ratio; both given → stretched; neither → fit inside `boxwid × boxht`,
  aspect preserved.
- Placed and referenced like any other object (edges, `at`, `with`; a
  picture is a rectangle).
- `alt "text"` sets the accessibility description (image only, v1).
- Text strings on an image are drawn as a separate text box centred on it.
- Formats: PNG, JPEG, GIF, and **SVG** (for icons, which stay sharp at any
  size). An SVG is embedded as PowerPoint's SVG picture together with a PNG
  fallback for older versions.
  Making that fallback needs an external rasteriser (for example
  `rsvg-convert`, from librsvg) on `PATH`; without it, an `.svg` is an error
  that names the missing tool. PNG, JPEG and GIF never need the tool.
  python-pptx cannot add an SVG (`add_picture` raises `TypeError`, checked),
  so the SVG picture is hand-written XML (checked against real PowerPoint:
  it renders the SVG itself, not the fallback, when they're made to differ).

### 3.6 Shared definitions: `include`

A deck typically holds many diagrams that share a house style — colors,
macros, defaults — so pikslide provides `include` to define these once and
bring them into each diagram, rather than copying them everywhere:

```pikslide
include "house.pik"
Web: box "Web" fill primary card            # a color variable, a macro
```

```pikslide
# house.pik: definitions only
boxwid = 1.2
primary = accent1 lighter 60%
define card { rad 8px stroke text1 }
```

- **Definitions only.** An included file may contain `define` macros,
  variable assignments (including `fill =`, `thickness =` …) and further
  `include`s. Any statement that draws an object, or a label, is an error.
  Placement, names and z-order therefore stay predictable, and reusable
  parts are written as macros (`define legend { [ … ] }`).
- **Same scope, in order.** Macros and variables defined by the file are
  visible from the `include` line onward, exactly as if written there.
- **House colors are variables** holding colors (§3.3); macros are for
  bundles of attributes such as `card`.
- **A macro's expression is one value.** An argument or a body that is
  an expression with an operator outside parentheses is pasted in as if
  in parentheses: with `define row { 5 - $1 }`, `row(1 + 1)` is
  `5 - (1 + 1)`, 3, not the `5 - 1 + 1`, 5, of pikchr's pasted text.
  Anything else, attributes such as `fill red`, is pasted in as text.
- **A macro that labels objects is a block**: `define m { [ A: box … ] }`
  keeps its names in it, and `P: m()` labels the block, so `P.A` is its
  `A`, however many times `m` is called. Labeled outside a block, a
  body's objects join the caller's names: called twice, its `A` is `A`
  and `A-2` (§3.1), and `A` then means the second. See
  [grammar.md](grammar.md), *Macros*.
- **Resolution.** The path is relative to the file containing the `include`,
  then to each `--include-path DIR`, and last to the files pikslide ships.
  A file already being read, the diagram itself or a file that includes
  this one, is passed over, so that a diagram named `dfd.pik` includes
  the `dfd.pik` pikslide ships; only when nothing else by that name is
  found is it an error, an include cycle.
  One is `figures.pik`: macros for diagrams whose shape is the point
  (cycles, chevrons, pyramids, funnels, Venn diagrams, a two-by-two matrix,
  a hub and its items), each drawing a block whose parts are named in it
  (`P: cycle4("Plan", "Do", "Check", "Act")`, then `P.S1`), at the size
  `figwid` and `fight` give; `pikslide --help figures` lists them.
  Another is `dfd.pik`: macros for a data flow diagram's parts, a
  process, a data store and an external entity, in DeMarco/Yourdon or
  Gane-Sarson notation (`Orders: dfdstore("D1", "Orders")`), whose edges
  are where a flow meets them, at sizes held in variables such as
  `dfdstorewid`; `pikslide --help dfd` lists them.
- **Local and contained.** Only local files are read, never URLs. The
  resolved path must lie under the including file's directory or under an
  `--include-path` directory: absolute paths and `..` escapes are rejected.
  A path is absolute on every platform with a drive (`C:\x`, or `D:x`,
  from D:'s own current directory), from a root (`/x`, `\x`, a UNC path)
  or from a home directory (`~`), though Windows' `os.path.isabs()` calls
  some of these relative; one that resolves onto another drive escapes.
  Diagnostics never quote the source line of an included file that failed
  the definitions-only check beyond the offending token. This matters
  because a diagram may be written by an LLM.
- Cycles are an error; nesting is limited to 50 levels (as for macros).
- **A macro cannot shadow a variable.** `define` and variable assignment
  share the token-substitution pass, so a macro named after an existing
  variable (a prelude color or default, a settings-file name, or one
  from an earlier `include`) would silently replace every later use of
  that name, including as an assignment target. `define <name> { … }` is
  an error when `<name>` is already a variable; see
  [grammar.md](grammar.md), *Macros*.

### 3.7 The prelude

Before every program, pikslide reads a **prelude**: a file of definitions that
ships with it (`src/pikslide/prelude.pik`). It follows the rules of an
included file (§3.6): definitions only.

```pikslide
# prelude.pik (excerpt)
black         = 0x000000
red           = 0xff0000
lightblue     = 0xadd8e6

accent1       = theme "accent1"   # accent2 … accent6 likewise
text1         = theme "tx1"
text2         = theme "tx2"
bg1           = theme "bg1"
bg2           = theme "bg2"
hlink         = theme "hlink"
hlinkfollowed = theme "folHlink"

boxwid        = 0.75
linewid       = 0.5
thickness     = 0.015
fill          = none
color         = text1     # text
stroke        = text1     # lines and outlines
margin        = 0.1       # text to sides
vmargin       = 0.05      # text to top and bottom

small         = 9pt
medium        = 10.5pt
large         = 12pt

layout        = ""
typeface      = ""
lang          = "ja-JP"

primary       = text2
emphasis      = accent1
```

- **It defines the CSS color names** as variables holding colors. Nothing
  about color names is special in the language: `red` is a variable, like
  `boxwid`.
- **It defines the theme-color names** `accent1`–`accent6`, `text1`, `text2`,
  `bg1`, `bg2`, `hlink` and `hlinkfollowed`, with `theme` (§3.3). They are ordinary
  variables, so a template's settings file can redefine or add them.
- **It defines the built-in defaults.** Default object sizes and drawing
  style (`boxwid`, `linewid`, `charwid`, `margin`, `vmargin`, `thickness`,
  `fill`, `color`, `stroke`, and so on) are defined here, so the defaults are readable and
  changeable in one place.
- **It defines the three text sizes** (§3.3). Lengths are inches internally,
  so `9pt` is 9/72 in; the PowerPoint writer converts back to points.
- **It defines `layout` and `typeface`**, both empty strings: the slide layout
  for a new slide and the font family (§3.3, §3.8). The PowerPoint writer
  reads them, not the layout stage. It defines `lang`, `ja-JP`: the
  language of East Asian text with no kana or Hangul (§3.3).
- **It defines the standard accent-color names** `primary` and `emphasis`,
  so a diagram that uses them runs with any template; a template's settings
  file (§3.8) gives them that template's own colors.
- **Everything in it can be overridden.** The prelude comes first, so an
  assignment in the program, or in an `include`d file, wins: `red = 0xcc0000`,
  `boxwid = 1.2`, `medium = 11pt`, or a project's house file that
  redefines a palette. New names are added the same way (`brand = 0x123456`).
- **It cannot be switched off.** The layout reads these variables, so a run
  without them would fail. A project's own definitions are layered on top of
  it, by an `include` (§3.6) or by a settings file (§3.8), which `--settings
  FILE` supplies from outside the program.
- **Names are lowercase**, like every variable. A capitalized name (`Red`,
  `DarkBlue`) is not a color — capitalization means an object label.
- **A hex literal is a color.** `0xRRGGBB` is a color value, not a number;
  decimal numbers are numbers.
- **`none` and `off`** (*no color*) cannot be written as a value, so they
  remain reserved words ([grammar.md](grammar.md), *Reserved words*).

### 3.8 Template settings

Which theme, which slide layout and which accent colors suit a diagram
depend on the template it goes into, and so do sensible text sizes. These
choices therefore belong to the template, not to the diagram and not to the
tool. Each `.potx` or `.pptx` used with `--template` can have a **settings
file**, found beside it or named with `--settings FILE`, which holds:

- the slide layout for a new slide (`layout`), which also fixes the master
  and so the theme (§3.3);
- the font (`typeface`, §3.3), and the language of Han text (`lang`,
  §3.3), for a template made for Chinese or Korean;
- the accent colors: which of the theme's colors the diagram uses for
  emphasis. `primary` and `emphasis` are the standard names (§3.7); a
  template may define others;
- the default text sizes (`small`, `medium`, `large`, §3.7).

The settings file is read after the prelude and before the program, so its
definitions override the prelude's, and the program's override its own. A
template without one gets the prelude's defaults and its Title and Content
layout (`layout`, below). A `.pik` still never names the file: the tool
finds it from the template, or the caller names it (§4).

**The template's own defaults.** A theme can have a default shape
(`<a:objectDefaults>`'s `spDef`; PowerPoint's *Set as Default Shape*).
PowerPoint uses it only for a shape inserted from its own UI, never for
one already in the file, so pikslide reads it itself: its text insets
set `margin` (left and right) and `vmargin` (top and bottom). The theme is
that of the master `layout` chooses (§3.3). So the order is:

1. the prelude;
2. the template's default shape;
3. the settings file;
4. the program.

Only insets the default shape actually writes count, and a side it leaves
out keeps the prelude's value; when left and right (or top and bottom)
differ, the larger is used. Nothing else in it is read: its fill, line
and text colors would apply to every object and every string at once
(`color` is the text color of a `text` object and a line's labels too); its text
size would come out larger than `large`; its default line's arrowhead
would turn every `line` into an arrow; and where and how text is placed
is pikslide's own. The built-in Office theme's default shape sets no
insets, so with no `--template` the prelude's values stand.

```pikslide
# corporate.theme.pik (beside corporate.potx)
layout        = "1_本文"   # the layout for a new slide; fixes the master too
typeface      = "BIZ UDPゴシック"
medium        = 12pt       # this template's diagram text size
primary       = text2      # the standard accent-color names
emphasis      = accent1
warning       = accent5    # any further names the template wants
```

- **Format.** The prelude's own: a file of definitions only, as in §3.6. It
  is read by the tool, not through `include`, so the path rules of §3.6 do not
  apply to finding it; the definitions-only rule does apply to its content.
- **Location.** Beside the template by default. `--settings FILE`
  names it explicitly, wherever it is (a shared folder, say); nothing is then
  looked for beside the template. The caller names it, so the path rules of
  §3.6 do not apply. A named file that does not exist is an error.
  `--settings` also works when no template is given, to set text sizes and
  accent colors for the built-in theme.
- **Name.** `<template name>.theme.pik` beside the template
  (`corporate.potx` → `corporate.theme.pik`).
- **`layout`** names a slide layout, used when pikslide makes a new slide
  from the template. A layout belongs to one master, so naming it also
  chooses the master and the theme. The prelude gives it the empty string, which means the first
  layout, master by master, with exactly one placeholder besides its
  title, subtitle, date, footer and slide number: a Title and Content
  layout, which most templates have. It is found by its placeholders, since
  many templates set no layout's type. Its placeholders are left off the
  new slide, the diagram going where its content placeholder was. With no
  such layout, it is the first layout of type `blank` in the first master,
  or that master's first layout. A layout named here or with `--layout`
  brings its title along, but not its content placeholders, however many
  it has: the diagram takes their place. A layout can also be named by
  its id, all digits (`layout = "2147483665"`): the number its master
  gives it, unique in the file, though PowerPoint doesn't show it. That is
  for a name two layouts share, often in different masters, which is an
  error that lists them, each with its id and master. A name that no
  layout has is an error that lists every layout the template has, with
  the same. `layout` can be set only in a settings file: assigning it in a
  program is an error, because a `.pik` never chooses the deck's structure.
  The caller can also name it with `--layout NAME` (or `ID`), which overrides the
  settings file's (so a script choosing a layout per template needs no
  settings file written for it); it needs `--template`.
- **The content area** is the rectangle of the slide the diagram goes in,
  at its top left (§4). It comes from the layout: its content placeholder,
  when it has exactly one (as above); otherwise, as on a blank or a
  two-column layout, the master's body placeholder, which is where the
  template sets text when a layout says nothing else; without one, as in
  some templates, the area below the layout's title, as wide as it, down
  to its date, footer and slide number; with none of those, the whole
  slide. It leaves the master's and the layout's own graphics (a title
  rule, a logo, a footer) where the template has them. To put the diagram
  somewhere else, choose another layout, or change the template's.
- **Strings.** A variable can hold a string, written as in text
  (`typeface = "…"`). A string is not a number and cannot be used in an
  expression; in v1 strings serve settings only, and a string variable is not
  accepted as the text of an object.
- **Accent colors** are ordinary color variables (§3.3) whose values are
  theme colors: `primary = text2`, or `primary = accent2 lighter 40%`. A
  value that is a theme color stays linked to the theme, so switching the
  template's theme restyles the diagram.

### 3.9 Links: `link` and `href`

An object, or one of its strings, can link somewhere, as PowerPoint's
*Link* does: to a web page, a file, or another slide of the deck.

```pikslide
Api: box "Order API" link "https://example.com/api"     # the box is a click target
box "Spec" "see the docs" href "https://example.com/docs"  # its second string is a hyperlink
box "Next" link "#next"                                 # a slide show goes on to the next slide
```

- **`link TARGET`** is an object attribute. The object links to TARGET as a
  click target in a slide show, and looks no different (`a:hlinkClick` on
  its `p:cNvPr`). On a line, the text boxes of its labels (§3.1) link too,
  and on an image, the text box over it. On a `[ … ]` block, grouped or
  not, it goes to each object drawn in it that has no `link` of its own: a
  PowerPoint group can't hold a link itself. It is an error on a `move` and
  on a `text` with no strings, which draw nothing to click, and a second
  `link` on one object is an error.
- **`href TARGET`** is a string attribute, as `color` is: the string right
  before it links to TARGET (`a:hlinkClick` on its run). PowerPoint draws a
  hyperlink underlined and in the theme's hyperlink color (`hlink`),
  whatever the run's own color (checked), so pikslide draws it so too. A
  string with a `color` of its own keeps that color, still underlined:
  written with PowerPoint's hyperlink-color extension (`ahyp:hlinkClr
  val="tx"`), which PowerPoint 2019 and later read; an earlier one shows
  the theme's color. Each string's paragraph ends in an end mark
  (`a:endParaRPr`) in its run's font, linking nowhere, as PowerPoint
  writes one: a PDF that PowerPoint saves leaves out the hyperlinks of a
  paragraph without one (checked). A second `href` on one string is an
  error.
- **Targets**, for both:

  | TARGET | Links to |
  |---|---|
  | `#next`, `#previous`, `#first`, `#last` | that slide of a slide show (`ppaction://hlinkshowjump`) |
  | `#N`, a number from 1 | the deck's slide N (`ppaction://hlinksldjump`) |
  | anything else | a URL (`https:`, `mailto:`, …) or a file by its path from the deck, written as given |

  Any other target that starts with `#`, and an empty one, is an error. A
  target written as given is not checked: PowerPoint reads one with spaces
  or Japanese in it as it is (checked). One that starts with `www.` is a
  warning: PowerPoint would open it as a file beside the deck, and a web
  page needs `https://` in front of it.
- **A slide by its number.** The deck the command writes has one slide
  (§4), so a link to any other is left out of it, and a string whose link
  it is is drawn as one that links nowhere, with a warning that the deck
  is a stand-in for one that has the slide: `--strict` makes it an
  error. `render_into()` (§6) links to the slide of that number in the
  deck it draws into, and raises `LayoutError` before drawing anything if
  the deck doesn't have it yet.
- **`--check`** (§5) gives an object's `link`, and its strings' `href`s as
  a list beside its `text`, `null` for a string with none.
- **`--renderer direct`** (§4) draws an `href` string underlined, as
  PowerPoint does, and its PDF links as PowerPoint's own PDF does
  (checked): an object's box, or a line and its labels, and a string's
  line, each to its URL or file. Where an object links somewhere, its
  strings' links are left out, as PowerPoint's PDF leaves them out. A
  slide-show jump, and `#1`, go to the page, the PDF's only one, even
  `#next`, as in PowerPoint's; a link to another slide goes nowhere.

## 4. Output model

A `.pik` never names a deck, slide or theme file. Those come from the command
line or the caller, so the same diagram can be reused in any deck.

```sh
pikslide diagram.pik [OUTPUT.pptx] [--template FILE] [--layout NAME|ID] [--settings FILE] [--png [PATH]] [--pdf [PATH]] [--renderer R]
```

`OUTPUT` omitted, the parsed tree is dumped instead of writing anything
(unless `--template` is given, see below). Otherwise a new one-slide
presentation is written there, and an existing file is overwritten. With
no `--template`, it has the built-in Office theme, and the slide is sized
to the diagram plus a margin: all of it that is drawn, a line's labels and
a callout's tip or leader line too, which can be outside their objects.

`--template deck.pptx` (or a `.potx`) makes it from that file instead, so
theme colors and fonts resolve the way the real deck will (see §3.3). The
slide is then the template's own size, made from a layout of its own
(§3.8), and the diagram's top left is at the top left of the content area
(§3.8): the slide looks as it will in the real deck, the master's title
rule, logo and footer clear of the diagram. When `OUTPUT` is omitted but
`--template` is given, it defaults to `INPUT` with its extension changed to
`.pptx` (`diagram.pik` → `diagram.pptx`).

A diagram is never scaled: the text sizes and line widths are the author's.
One bigger than its content area runs past it, to the right and down, and
that is a warning naming both sizes.

`OUTPUT` is always a `.pptx`. `--png` and `--pdf` are a post-processing
step on top of it: after the deck is written, its slide is also rendered
to a PNG or a PDF, at `PATH`, or when `PATH` is omitted at `OUTPUT` with
its extension changed (`diagram.pptx` → `diagram.png`). Both need a deck
to be written, so they are errors with no `OUTPUT` (and no `--template`)
or with `--check`, and `PATH` must end in `.png`/`.pdf`. Rendering uses
PowerPoint through COM automation when it is reachable (Windows, or WSL
with a Windows PowerPoint install), since that is the renderer the output
is meant for. Where it isn't, or fails, pikslide draws the picture itself
(`direct`), with a note (not a warning: it says how the image was made,
not that anything is wrong with the diagram, so `--strict` leaves it
alone) that it isn't PowerPoint's. What drew each picture is named:
`wrote diagram.png (drawn by PowerPoint)`.

`direct` draws from the layout, not from the deck, what the deck has, as
PowerPoint draws it: each preset's own outline (ECMA-376's), its shaded
faces, turned and flipped; arrowheads at PowerPoint's sizes; text in the
fonts `fit` measured with, where PowerPoint sets it, a bold the font has
no face for emboldened as PowerPoint does it; images. It draws on
the deck's slide, a `--template`'s its size, but not the template's
background, its master's graphics or its placeholders. It can differ
from PowerPoint's picture a little (where a line of text breaks, a
baseline by a pixel, an arrowhead's or a dash's shape), and it never
shows text overflowing its shape, being drawn in the fonts that made
room for it: the warnings and `--strict` tell that. Its PDF is the same
picture as its PNG. It needs no program of its own (an SVG image needs
`rsvg-convert`, as for the deck).

`--renderer powerpoint|direct|libreoffice` uses only that one; the
default, `auto`, is PowerPoint, then `direct`. LibreOffice, a different
rendering engine, is used only when named.

`pikslide --version` prints the installed version (`pikslide 1.2.3`, for
version 1.2.3).

## 5. Diagnostics

Humans and LLMs both need errors they can act on.

- Every error carries `file:line:column`, the source line, and a caret: a
  layout error's at the statement, name or expression it is about. The
  file is the included one when the error is inside an `include` (§3.6),
  and the settings file when it is in that (§3.8). An error inside a
  macro's expansion points at the macro's body, in its `define`, or at
  the call, when what it is about came in an argument. An error about no
  place in the source, such as a `--layout` the template hasn't, carries
  none.
- Using the built-in theme because none was supplied is a **warning** (§3.3).
- Text wider than a fixed-size object's text area is a **warning** (§3.3).
- A preset's handle longer than the preset draws it is a **warning** (§3.4).
- A diagram bigger than the content area of a `--template`'s slide is a
  **warning** that names the objects running past it (§4). So is one on
  a placeholder the slide keeps, such as a Title Slide layout's title,
  which is where its master's body placeholder is (§3.8). A line or an
  object drawn `invis`, with no fill, doesn't count, but for its text.
- Objects, text and lines that overlap are **warnings**, each naming the
  two things that do: two objects that partly overlap; text on text (an
  object's strings, or a line's labels, on another's); a line's label on
  another line, or partly on an object; a line passing through an object
  other than the ones at its ends, or through an object's text. An
  overlap that is meant doesn't warn: an object wholly inside another (a
  frame round a group, a pin on a map), an object drawn `behind` another
  (that one, or one it is behind in turn, §3.1: three circles of a Venn
  diagram, each behind the one before), and a line's ends on the objects
  they join. A
  circle or an ellipse is taken as its outline, a diamond as its four
  corners, a `text` object as its strings, and any other object, preset
  shapes too, as its bounding box. What isn't drawn doesn't count: a
  `stroke invis` line, and a `stroke invis` object with no fill but for
  its text.
- A line's label on the line itself, or off it, is a **warning** naming
  the line. A bent line's labels go at the middle of the box round it,
  which may be on none of its segments.
- A callout whose box has no outline (`callout1`, `accentCallout1`, and
  their 2 and 3), with no fill, is a **warning**: only its lines show.
- A font that is not installed, so `fit` measured with a substitute, is a
  **warning** (§3.3), and so is one installed where PowerPoint doesn't
  draw with it, and one with no glyphs for some of the text set in it.
- Unknown names (color, theme slot, preset, image path) are
  **errors with suggestions**, not silent fallbacks. A slide layout name
  that no layout has, or that two share, is an error that lists the
  template's layouts, each with its id and master (§3.8).
- `--strict` makes a **stand-in** an error: the built-in theme in place of
  a `--template`, or a substitute for a font that is not installed, or
  one PowerPoint doesn't draw with. All three mean the output is not what
  the deck will really show. Text overflowing
  a fixed-size object stays a warning: it is a fact about the diagram,
  visible in the output itself.
- A `define` naming an already-defined variable is an **error** (§3.6).
- A reserved word written as a variable's or a macro's name is an
  **error** that says so (`'path' is a reserved word: a variable needs
  another name`), not a bare "unexpected token".
- A reserved word that isn't supported, `mono` or `monospace`, is an
  **error** that says so, not a word accepted and ignored: a diagram
  written with one would look as if it worked. It can come back later,
  doing what it says, without breaking a diagram
  ([grammar.md](grammar.md), *Reserved words*).
- `--check` lays the source out without writing anything and prints the
  result as JSON, for an LLM or a tool to read: the errors; the warnings,
  each a `message` and the `objects` it names, by the names in the object
  list; the slide the diagram would go on -- its left and top edges in the
  diagram's coordinates, its size, and the placeholders it keeps beside
  the diagram (§4) -- and each drawn object's name, kind, text and place:
  `x`, `y`, `wid` and `ht` as `A.x`, `A.y`, `A.wid` and `A.ht` give them,
  and a callout's `tip`, which is often outside them, and its `leader`
  line's points, tip last, whose bends can be too; or a line's `points`,
  and its `labels`, each an `x`, `y`, `wid` and `ht`, which can stick out
  past it, and for an `aligned` line's, the `angle` it is turned to, with
  `wid` and `ht` the box round it turned. The box round all of these is all that is drawn. An
  object that links somewhere has its `link`, and one whose strings do,
  their `href`s, a list beside its `text` (§3.9). Without
  `--check`, diagnostics are plain text.
- An error names the help topics that explain it (`see: pikslide --help
  box`; in JSON, each error's `help` list): the syntax error's statement
  class or keyword, or the list an unknown name belongs to (`colors`,
  `shapes`, …).

## 6. Use from other tools

- The diagram is written as native shapes directly, so a caller need not
  render a PNG, or convert a rendered diagram to shapes afterwards.
- **The library** draws a diagram onto a slide that a tool assembling a
  deck has, with python-pptx:

  ```python
  import pikslide
  from pptx.util import Inches

  doc = pikslide.parse(source, base_dir=".")
  result = pikslide.layout(doc, template="corporate.potx")
  names = pikslide.render_into(slide, result, origin=(Inches(1), Inches(1.5)))
  ```

  `parse()` takes the source and the directory its `include`s and images
  resolve against, and, as `path=`, the file it was read from, which an
  `include` passes over (§3.6). `layout()` takes the template the deck is made from, as
  `--template` does: `fit` measures text in its theme's fonts, and its
  settings file (§3.8; `settings=` names another) sets the text sizes and
  colors. With none, the built-in Office theme stands in, which is a
  warning. The theme is that of the master the slide's layout belongs to,
  named by `slide_layout=` as `--layout` names it, or else by the settings
  file's `layout`: a template whose masters differ in their fonts needs
  it. `render_into()` draws onto `slide`, a python-pptx slide, on top
  of what it has, with the top left of all that is drawn at `origin`, in
  EMU as python-pptx measures a slide. A diagram is never scaled (§4).
  Each shape is named as §3.1 says, with `-<name_suffix>` after it when
  `name_suffix=` is given, and `render_into()` returns each object's name
  mapped to the one its shape got. A link to a slide by its number (§3.9)
  is to that slide of the deck `slide` is in; one the deck doesn't have is
  a `LayoutError`, raised before anything is drawn.

  `result.objects()` and `result.warnings()` are `--check`'s object list
  and warnings (§5). The box round the objects is all that is drawn, so a
  caller places the diagram by it: aligns it in a cell, or finds it
  doesn't fit and revises the `.pik`. It is the box round all of these
  together: each object's own box (`x`, `y`, `wid`, `ht`, with `x` and `y`
  its center), a callout's `leader` points, a line's `points`, and the
  box of each of its `labels`. Leaving out the labels or the leader line
  can make it smaller than what is drawn. Unlike with `--template`, a diagram
  bigger than the template slide's content area, or on a placeholder it
  keeps, isn't a warning: where it goes is the caller's.

  Errors are `pikslide.PikSyntaxError` and `pikslide.LayoutError`, each
  with its `message`, and its `line`, `file` (None for the source parsed)
  and `pos`, a character offset into that file's text; a LayoutError's
  are None when it is about no place in the source. These,
  `pikslide.Layout` and the three functions are the whole library; the
  rest of the package can change between versions.
- **`pikslide --help TOPIC`** answers from the installed package, so a
  person or an LLM writing a diagram needs no repository: a keyword
  (`box`, `chop`, `fill`, …) gives its synopsis, the attributes it takes and
  its defaults; a list (`keywords`, `classes`, `attributes`, `flags`,
  `colors`, `shapes`, `variables`, `prelude`) is built from the source
  itself, so it can't go stale. On a terminal the text is formatted and
  paged; piped, it is plain text. `pikslide --help` alone lists the
  topics, `pikslide --help intro` is the language in one page, the place
  to start, and `pikslide --help llm` is all it takes to write a diagram,
  in one text for an LLM. These manuals aren't help topics.

## 7. Acknowledgments

pikslide traces its lineage through two earlier languages. Brian
Kernighan's `pic` (1984) introduced sequential, relative placement of
named objects — draw one thing, then the next one relative to it — rather
than absolute coordinates. D. Richard Hipp's [pikchr](https://pikchr.org/)
carried that idea into a full, modern language, emitting SVG. pikslide's
parser and layout engine began as a direct port of pikchr's own
(`pikchr.y`), and the port goes well beyond syntax — default object sizes,
placement and chaining math, and edge geometry are all inherited from it,
not rebuilt from scratch. pikslide's own design departs from there where a
diagram that lives inside a PowerPoint slide, rather than becoming an SVG
picture, calls for a different answer: native, editable, themed shapes
instead of drawn paths, among the other choices this specification
describes.
