"""Recursive-descent parser for diagram source, built on the token stream
produced by :mod:`pikslide.pik.macros` (which already lexes and expands
``#define`` macros).

This is a hand-written parser rather than a generated LALR one, so a few
grammar rules (chiefly around ``position``) are implemented with small
bounded backtracking instead of grammar-level precedence declarations;
see comments at each such spot.
"""

from __future__ import annotations

import functools
import re

from . import ast
from .macros import expand_macros
from .tokens import (EDGE_NAMES, PikSyntaxError, Token, TokType, is_hex_number, is_reserved, nth_value,
                     numeric_value, reserved_name_message, unescape_string)

_DIR_NAME = {
    TokType.UP: "up",
    TokType.DOWN: "down",
    TokType.LEFT: "left",
    TokType.RIGHT: "right",
}

_NUMPROP_NAME = {
    TokType.WIDTH: "width",
    TokType.HEIGHT: "height",
    TokType.RADIUS: "radius",
    TokType.DIAMETER: "diameter",
}

_BOOLPROP_NAME = {
    TokType.ALIGNED: "aligned",
    TokType.CW: "cw",
    TokType.CCW: "ccw",
    TokType.GROUP: "group",
    TokType.VERTICAL: "vertical",
    TokType.WRAP: "wrap",
}

# The attributes only a `stroke` group can hold (docs/grammar.md, Objects).
_STROKE_BOOL_NAME = {
    TokType.INVIS: "invis",
    TokType.THICK: "thick",
    TokType.THIN: "thin",
    TokType.SOLID: "solid",
}

_ARROW_KIND = {
    TokType.LARROW: "left",
    TokType.RARROW: "right",
    TokType.LRARROW: "both",
}

_DASHPROP_NAME = {TokType.DASHED: "dashed", TokType.DOTTED: "dotted"}
_STROKE_ONLY = set(_STROKE_BOOL_NAME) | set(_DASHPROP_NAME) | {TokType.THICKNESS}

# string-attr (docs/grammar.md, Objects): binds to the STRING right
# before it. `color` is one too, but takes a value, so it's parsed apart.
_STRING_ATTR_NAME = {
    TokType.CENTER: "center",
    TokType.ABOVE: "above",
    TokType.BELOW: "below",
    TokType.ITALIC: "italic",
    TokType.BOLD: "bold",
    TokType.BIG: "big",
    TokType.SMALL: "small",
    # pikslide ext: docs/grammar.md, Objects (string-attr)
    TokType.MAJOR: "major",
    TokType.MEDIUM: "medium",
    TokType.LARGE: "large",
}

# The object-level justification (docs/spec.md SS3.1): all strings at once.
_JUSTIFY_NAME = {TokType.LJUST: "ljust", TokType.RJUST: "rjust"}

# Where in the text area its strings go up and down (docs/spec.md SS3.3).
# Edge names too: after a dot, before `of` and after `with`, each of
# which takes its own.
_ANCHOR_NAME = {TokType.TOP: "top", TokType.BOTTOM: "bottom"}

# Reserved words no rule uses, each an error wherever an attribute can
# stand (docs/grammar.md, Reserved words): reserved, so that it can come
# back, doing what it says, without breaking a diagram.
_UNSUPPORTED = {
    TokType.MONO: "there's no monospace text",
}

_DOTL_PROP_NAME = {
    TokType.WIDTH: "width",
    TokType.HEIGHT: "height",
    TokType.RADIUS: "radius",
    TokType.DIAMETER: "diameter",
    TokType.THICKNESS: "thickness",
    TokType.DASHED: "dashed",
    TokType.DOTTED: "dotted",
    TokType.FILL: "fill",
    TokType.COLOR: "color",
    TokType.STROKE: "stroke",
}

_PSEUDOVAR_NAME = {
    TokType.FILL: "fill",
    TokType.COLOR: "color",
    TokType.STROKE: "stroke",
    TokType.THICKNESS: "thickness",
}

# The reserved words a variable statement can assign (docs/grammar.md,
# `lvalue`).
_LVALUE_KEYWORDS = {
    TokType.FILL, TokType.COLOR, TokType.STROKE, TokType.THICKNESS,
    TokType.SMALL, TokType.MEDIUM, TokType.LARGE,
}

_ASSIGN_OP = {
    TokType.ASSIGN: "=",
    TokType.PLUS: "+=",
    TokType.MINUS: "-=",
    TokType.STAR: "*=",
    TokType.SLASH: "/=",
}

# The edge keywords. The other names of points (EDGE_NAMES) are IDs.
_EDGE_TOKENS = {
    TokType.CENTER,
    TokType.TOP,
    TokType.BOTTOM,
    TokType.START,
    TokType.END,
    TokType.RIGHT,
    TokType.LEFT,
}

_EXPR_START = {
    TokType.NUMBER,
    TokType.ID,
    TokType.LP,
    TokType.MINUS,
    TokType.PLUS,
    TokType.FUNC1,
    TokType.FUNC2,
    TokType.DIST,
    TokType.PLACENAME,
    TokType.THIS,
    TokType.NTH,
    TokType.LAST,
}

# Tokens that can start a `basetype` (docs/grammar.md, Objects): the
# core CLASSNAME/STRING/'[' plus `shape`/`image` (ext).
_BASETYPE_START = {TokType.CLASSNAME, TokType.STRING, TokType.LB, TokType.SHAPE, TokType.IMAGE}

# The classes a bare length can follow, their strings first: `line "a" 2`.
_LENGTH_AFTER_TEXT = {"line", "arrow", "spline", "arc", "move"}

_OBJECT_START = {TokType.PLACENAME, TokType.THIS, TokType.NTH, TokType.LAST}

# A word of a handle's name (`adjust NAME`): a variable's name, or a reserved word.
_HANDLE_WORD = re.compile(r"[a-z][a-z0-9_]*")


class Parser:
    def __init__(self, tokens: list[Token]):
        self.toks = tokens
        self.i = 0

    # -- low-level helpers --------------------------------------------------

    def peek(self, offset: int = 0) -> Token | None:
        j = self.i + offset
        return self.toks[j] if j < len(self.toks) else None

    def at(self, *types: TokType) -> bool:
        t = self.peek()
        return t is not None and t.type in types

    def advance(self) -> Token:
        t = self.toks[self.i]
        self.i += 1
        return t

    def expect(self, type_: TokType) -> Token:
        t = self.peek()
        if t is None or t.type != type_:
            self._error(f"expected {type_.name}")
        return self.advance()

    def _error(self, message: str):
        t = self.peek()
        last = self.toks[-1] if self.toks else None
        line = t.line if t is not None else (last.line if last is not None else 0)
        text = t.text if t is not None else ""
        pos = t.pos if t is not None else (last.pos if last is not None else 0)
        file = t.file if t is not None else (last.file if last is not None else None)
        raise PikSyntaxError(message, line, text, pos=pos, file=file)

    def _starts_expr(self) -> bool:
        return self.at(*_EXPR_START)

    def _at_edge_name(self, offset: int = 0) -> bool:
        """At an edge name (`ne`, `c`, ...: EDGE_NAMES): an ID, a point
        only where one can stand, an ordinary name elsewhere."""
        t = self.peek(offset)
        return t is not None and t.type == TokType.ID and t.edge is not None

    def _at_edge_of(self) -> bool:
        """At an edge before `of` (`ne of A`, `1 ne of A`): an edge
        keyword, or an edge name, which is a point there only."""
        if self.at(*_EDGE_TOKENS):
            return True
        nxt = self.peek(1)
        return self._at_edge_name() and nxt is not None and nxt.type == TokType.OF

    # -- top level ------------------------------------------------------

    def parse_document(self) -> ast.Document:
        statements = self.parse_statement_list()
        if self.i != len(self.toks):
            self._error("unexpected trailing tokens")
        return ast.Document(statements=statements)

    def parse_statement_list(self) -> list[ast.Statement]:
        stmts: list[ast.Statement] = []
        s = self.parse_statement()
        if s is not None:
            stmts.append(s)
        while self.at(TokType.EOL):
            self.advance()
            s = self.parse_statement()
            if s is not None:
                stmts.append(s)
        return stmts

    def parse_statement(self) -> ast.Statement | None:
        t = self.peek()
        if t is None or t.type in (TokType.EOL, TokType.RB):
            return None

        nxt = self.peek(1)
        if is_reserved(t) and t.type not in _LVALUE_KEYWORDS and nxt is not None and nxt.type == TokType.ASSIGN:
            self._error(reserved_name_message(t.text, "a variable"))

        if t.type in (TokType.UP, TokType.DOWN, TokType.LEFT, TokType.RIGHT):
            self.advance()
            return ast.DirectionStatement(_DIR_NAME[t.type])

        if t.type == TokType.ID or t.type in _LVALUE_KEYWORDS:
            name_tok = self.advance()
            op_tok = self.expect(TokType.ASSIGN)
            value = self.parse_value()
            return ast.AssignStatement(name_tok.text, _ASSIGN_OP[op_tok.code], value)

        if t.type == TokType.PLACENAME:
            nxt = self.peek(1)
            if nxt is not None and nxt.type == TokType.COLON:
                label = self.advance().text
                self.advance()  # COLON
                after = self.peek()
                if after is not None and after.type in _BASETYPE_START:
                    base, attrs = self.parse_unnamed_statement()
                    return ast.ObjectStatement(label=label, base=base, attributes=attrs)
                pos = self.parse_position()
                return ast.LabelPosition(label, pos)
            self._error("expected ':' after label")

        if t.type in _BASETYPE_START:
            base, attrs = self.parse_unnamed_statement()
            return ast.ObjectStatement(label=None, base=base, attributes=attrs)

        self._error("unexpected token at start of statement")

    # -- objects ----------------------------------------------------------

    def parse_unnamed_statement(self) -> tuple[ast.Basetype, list[ast.Attribute]]:
        # unnamed-statement ::= basetype { text } attribute-list
        # (docs/grammar.md, Objects): strings may come first, before a
        # leading distance, and anywhere among the attributes after it.
        base = self.parse_basetype()
        attrs: list[ast.Attribute] = []
        line = isinstance(base, ast.ClassBase) and base.classname in _LENGTH_AFTER_TEXT
        while self.at(TokType.STRING):
            attrs.append(self._parse_text(length_may_follow=line))
        attrs += self.parse_attribute_list()
        self._check_misplaced_attribute()
        return base, attrs

    def _parse_text(self, length_may_follow: bool = False) -> ast.TextAttribute:
        """text ::= STRING { string-attr }: a line of text, and the string
        attributes that belong to it."""
        text = unescape_string(self.advance().text)
        return ast.TextAttribute(text, *self.parse_string_attrs(length_may_follow))

    def _check_misplaced_attribute(self) -> None:
        """A clearer error than "unexpected token" for the words that are
        valid in an object, just not where they were written."""
        t = self.peek()
        if t is None:
            return
        if t.type in _STRING_ATTR_NAME or t.type in (TokType.COLOR, TokType.HREF) or self._at_word(*ast.LIST_STYLES):
            self._error(f"'{t.text}' is a string attribute: write it right after the string it applies to")
        if self._at_word("level") or t.type == TokType.NUMBER and self._at_word("level", offset=-1):
            self._error("'level' goes after 'bullet' or 'number', and its kind if it has one: \"item\" bullet level 2")
        if t.type in _STROKE_ONLY:
            self._error(f"'{t.text}' is a stroke attribute: write it after 'stroke' (e.g. 'stroke {t.text}')")

    def parse_basetype(self) -> ast.Basetype:
        if self.at(TokType.CLASSNAME):
            return ast.ClassBase(self.advance().text)
        if self.at(TokType.STRING):
            text = unescape_string(self.advance().text)
            return ast.TextBase(text, *self.parse_string_attrs())
        if self.at(TokType.LB):
            self.advance()
            statements = self.parse_statement_list()
            self.expect(TokType.RB)
            return ast.BlockBase(statements)
        if self.at(TokType.SHAPE):
            self.advance()
            return ast.ShapeBase(self.parse_preset_name())
        if self.at(TokType.IMAGE):
            self.advance()
            path_tok = self.expect(TokType.STRING)
            return ast.ImageBase(unescape_string(path_tok.text))
        self._error("expected an object class, a string, '[', 'shape', or 'image'")

    def parse_preset_name(self) -> str:
        # preset-name ::= ID | CLASSNAME (ext; docs/grammar.md, Objects) --
        # CLASSNAME too, since some preset names ("ellipse", "diamond",
        # "line", "arc") already lex as class-name tokens. Matched
        # case-insensitively downstream (layout._resolve_preset_name), so
        # an uppercase-led spelling ("ROUNDRECT"), which the lexer can only
        # produce as a PLACENAME, must be accepted here too -- this is the
        # one position right after `shape` where that can't be ambiguous
        # with an object reference.
        if self.at(TokType.ID, TokType.CLASSNAME, TokType.PLACENAME):
            return self.advance().text
        self._error("expected a preset shape name")

    def _at_word(self, *words: str, offset: int = 0) -> bool:
        """At one of `words`, a contextual one: not reserved, an ID or a
        class name where it means nothing else."""
        t = self.peek(offset)
        return t is not None and t.type in (TokType.ID, TokType.CLASSNAME) and t.text in words

    def _parse_list_mark(self) -> ast.ListMark:
        """list-mark ::= ( "bullet" | "number" ) [ kind ] [ "level" NUMBER ]
        (docs/grammar.md, Objects)."""
        kind = self.advance().text
        style = self.advance().text if self._at_word(*ast.LIST_STYLES[kind]) else ""
        level = 1
        if self._at_word("level"):
            self.advance()
            t = self.peek()
            if t is None or t.type != TokType.NUMBER or t.text not in map(str, range(1, ast.LIST_LEVELS + 1)):
                self._error(f"'level' takes a whole number from 1 to {ast.LIST_LEVELS}")
            level = int(self.advance().text)
        return ast.ListMark(kind, style, level)

    def parse_string_attrs(
        self, length_may_follow: bool = False,
    ) -> tuple[list[str], ast.Expr | None, str | None, ast.ListMark | None]:
        """The `string-attr`s after one STRING: its flags, its own `color`
        value if it has one, its `href` target if it has one (issue #91),
        and its bullet or number if it has one. Where a line's length may
        follow (`line "a" gap`), `bullet` or `number` alone is a variable,
        as it is not reserved."""
        flags: list[str] = []
        color: ast.Expr | None = None
        href: str | None = None
        mark: ast.ListMark | None = None
        while True:
            t = self.peek()
            if t is None:
                break
            if t.type in _STRING_ATTR_NAME:
                self.advance()
                flags.append(_STRING_ATTR_NAME[t.type])
            elif t.type == TokType.COLOR:
                if color is not None:
                    self._error("a string can have only one 'color'")
                self.advance()
                color = self.parse_color_value()
            elif t.type == TokType.HREF:
                if href is not None:
                    self._error("a string can have only one 'href'")
                self.advance()
                href = unescape_string(self.expect(TokType.STRING).text)
            elif self._at_word(*ast.LIST_STYLES) and not (
                    length_may_follow and not self._at_word("level", *ast.LIST_STYLES[t.text], offset=1)):
                if mark is not None:
                    self._error("a string can have only one 'bullet' or 'number'")
                mark = self._parse_list_mark()
            else:
                break
        return flags, color, href, mark

    def parse_attribute_list(self) -> list[ast.Attribute]:
        attrs: list[ast.Attribute] = []
        if self._starts_expr():
            attrs.append(ast.LeadingDirection(self.parse_relexpr()))
        seen_at = False
        seen_link = False
        justify: str | None = None
        anchor: str | None = None
        while True:
            t = self.peek()
            # Semantic errors, reported where the second one is written:
            # one position per object, one target to link to, one side to
            # justify to, and one end to set the text at.
            if t is not None and t.type == TokType.AT:
                if seen_at:
                    self._error("an object can have only one 'at'")
                seen_at = True
            if t is not None and t.type == TokType.LINK:
                if seen_link:
                    self._error("an object can have only one 'link'")
                seen_link = True
            if t is not None and t.type in (TokType.LJUST, TokType.RJUST):
                name = _JUSTIFY_NAME[t.type]
                if justify is not None and justify != name:
                    self._error("'ljust' and 'rjust' cannot both be given")
                justify = name
            if t is not None and t.type in _ANCHOR_NAME:
                name = _ANCHOR_NAME[t.type]
                if anchor is not None and anchor != name:
                    self._error("'top' and 'bottom' cannot both be given")
                anchor = name
            # A string is never an attribute's argument here (`alt`, `link`,
            # `href`, `theme` and `image` take theirs themselves): it's a
            # line of text.
            if t is not None and t.type == TokType.STRING:
                attrs.append(self._parse_text())
                continue
            attr = self._try_parse_attribute()
            if attr is None:
                break
            attrs.append(attr)
        return attrs

    def _parse_stroke_attrs(self) -> list[ast.Attribute]:
        """After `stroke`: an optional color value first, then any of the
        line's own attributes (docs/grammar.md, Objects). The color can
        only come first, so that a following `dashed`/`dotted` value is
        never mistaken for it, or it for theirs."""
        attrs: list[ast.Attribute] = []
        if self.at(TokType.THEME, TokType.NOCOLOR) or self._starts_expr():
            attrs.append(ast.ColorProperty("stroke", self.parse_color_value()))
        while True:
            t = self.peek()
            if t is None:
                break
            if t.type == TokType.THICKNESS:
                self.advance()
                attrs.append(ast.NumProperty("thickness", self.parse_relexpr()))
            elif t.type in _DASHPROP_NAME:
                self.advance()
                value = self.parse_expr() if self._starts_expr() else None
                attrs.append(ast.DashProperty(_DASHPROP_NAME[t.type], value))
            elif t.type in _STROKE_BOOL_NAME:
                self.advance()
                attrs.append(ast.BoolProperty(_STROKE_BOOL_NAME[t.type]))
            else:
                break
        if not attrs:
            self._check_old_link_color()
            self._error("expected a color or a stroke attribute after 'stroke'")
        return attrs

    def _try_parse_attribute(self) -> ast.Attribute | None:
        t = self.peek()
        if t is None:
            return None
        tt = t.type

        if tt in _UNSUPPORTED:
            self._error(f"'{t.text}' isn't supported: {_UNSUPPORTED[tt]}; leave it out")

        if tt in _NUMPROP_NAME:
            self.advance()
            return ast.NumProperty(_NUMPROP_NAME[tt], self.parse_relexpr())

        if tt == TokType.FILL:
            self.advance()
            return ast.ColorProperty("fill", self.parse_color_value())

        if tt == TokType.STROKE:
            self.advance()
            return ast.Stroke(self._parse_stroke_attrs())

        if tt in _JUSTIFY_NAME:
            self.advance()
            return ast.Justify(_JUSTIFY_NAME[tt])

        if tt in _ANCHOR_NAME:
            self.advance()
            return ast.Anchor(_ANCHOR_NAME[tt])

        if tt == TokType.GO:
            self.advance()
            if self.at(TokType.UP, TokType.DOWN, TokType.LEFT, TokType.RIGHT):
                return self._parse_go_direction()
            return self._parse_move_heading("go")

        if tt in (TokType.UP, TokType.DOWN, TokType.LEFT, TokType.RIGHT):
            return self._parse_go_direction()

        if tt == TokType.THEN:
            self.advance()
            if self.at(TokType.HEADING) or self._starts_expr():
                return self._parse_move_heading("then", consumed_keyword=True)
            return ast.Then()

        if tt == TokType.CLOSE:
            self.advance()
            return ast.Close()

        if tt == TokType.CHOP:
            self.advance()
            return ast.Chop()

        if tt == TokType.FROM:
            self.advance()
            return ast.From_(self.parse_position())

        if tt == TokType.TO:
            self.advance()
            return ast.To(self.parse_position())

        if tt in _BOOLPROP_NAME:
            self.advance()
            return ast.BoolProperty(_BOOLPROP_NAME[tt])

        if tt in _ARROW_KIND:
            self.advance()
            return ast.ArrowDirection(_ARROW_KIND[tt])

        # `start`/`end` begin no other attribute: a position that does
        # (`end of L`) only follows `from`, `to`, `at` and the like, which
        # read it themselves.
        if tt in (TokType.START, TokType.END):
            end = self.advance().edge
            word = self.peek()
            # diamond and oval lex as class names, none as a color word.
            if word is None or _HANDLE_WORD.fullmatch(word.text) is None:
                self._error(f"expected an arrowhead after '{end}': triangle, open, stealth, diamond, "
                            "oval or none")
            kind = self.advance().text
            size = self.advance().text if self.at(TokType.SMALL, TokType.LARGE) else None
            return ast.Arrowhead(end, kind, size)

        if tt == TokType.AT:
            self.advance()
            return ast.At(self.parse_position())

        if tt == TokType.WITH:
            self.advance()
            if self.at(TokType.DOT_E):
                self.advance()
            edge = self.parse_edge()
            self.expect(TokType.AT)
            return ast.With(edge, self.parse_position())

        if tt == TokType.SAME:
            self.advance()
            if self.at(TokType.AS):
                self.advance()
                return ast.Same(self.parse_object())
            return ast.Same(None)

        if tt == TokType.FIT:
            self.advance()
            return ast.Fit()

        if tt == TokType.BEHIND:
            self.advance()
            return ast.Behind(self.parse_object())

        if tt == TokType.ALT:
            self.advance()
            text_tok = self.expect(TokType.STRING)
            return ast.Alt(unescape_string(text_tok.text))

        if tt == TokType.LINK:
            self.advance()
            target_tok = self.expect(TokType.STRING)
            return ast.Link(unescape_string(target_tok.text))

        if tt == TokType.ADJUST:
            self.advance()
            return ast.Adjust(self._parse_handle_name(), self.parse_relexpr())

        if tt == TokType.TIP:
            self.advance()
            self.expect(TokType.AT)
            return ast.Tip(self.parse_position())

        if tt == TokType.ROTATE:
            self.advance()
            return ast.Rotate(self.parse_expr())

        if tt == TokType.FLIP:
            return ast.Flip(self.advance().code)

        if tt == TokType.ATTACH:
            self.advance()
            return ast.Attach()

        if tt == TokType.PATH:
            self.advance()
            word = self.peek()
            if word is None or _HANDLE_WORD.fullmatch(word.text) is None:
                self._error("expected a connector's form after 'path': straight, elbow or curved")
            return ast.ConnectorPath(self.advance().text)

        return None

    def _parse_handle_name(self) -> str:
        """A handle's name after `adjust`: words joined by dots, any of
        which may be a reserved word (`shaft.width`, `head.length`, `adj1`)."""

        def is_word(t: Token | None) -> bool:
            return t is not None and _HANDLE_WORD.fullmatch(t.text) is not None

        if not is_word(self.peek()):
            self._error("expected a handle's name after 'adjust' (head.length, adj1, ...)")
        words = [self.advance().text]
        while self.at(TokType.DOT_L, TokType.DOT_XY, TokType.DOT_E) and is_word(self.peek(1)):
            self.advance()
            words.append(self.advance().text)
        return ".".join(words)

    def _parse_go_direction(self) -> ast.GoDirection:
        dir_tok = self.advance()
        direction = _DIR_NAME[dir_tok.type]
        if self.at(TokType.UNTIL) or self.at(TokType.EVEN):
            if self.at(TokType.UNTIL):
                self.advance()
                self.expect(TokType.EVEN)
            else:
                self.advance()
            self.expect(TokType.WITH)
            return ast.GoDirection(direction, even_with=self.parse_position())
        return ast.GoDirection(direction, amount=self.parse_optrelexpr())

    def _parse_move_heading(self, keyword: str, consumed_keyword: bool = False) -> ast.MoveHeading:
        # keyword ('then'/'go') token already consumed by the caller.
        amount = self.parse_optrelexpr()
        if self.at(TokType.HEADING):
            self.advance()
            angle = self.parse_expr()
            return ast.MoveHeading(keyword, amount, angle=angle)
        if self._at_edge_name():
            return ast.MoveHeading(keyword, amount, edge=self.advance().edge)
        # `go ne`: a point right after `go` or `then`, with no amount,
        # was read as the amount, a variable of that name.
        if amount.percent is None and isinstance(amount.abs, ast.Var) and amount.abs.name in EDGE_NAMES:
            return ast.MoveHeading(keyword, ast.RelExpr(), edge=EDGE_NAMES[amount.abs.name])
        self._error(f"expected 'heading' or a compass point after '{keyword}'")

    # -- expressions --------------------------------------------------------

    def parse_expr(self, min_prec: int = 0) -> ast.Expr:
        left = self.parse_unary()
        while True:
            t = self.peek()
            if t is None:
                break
            if t.type in (TokType.PLUS, TokType.MINUS):
                prec = 1
                op = "+" if t.type == TokType.PLUS else "-"
            elif t.type in (TokType.STAR, TokType.SLASH):
                prec = 2
                op = "*" if t.type == TokType.STAR else "/"
            else:
                break
            if prec < min_prec:
                break
            self.advance()
            right = self.parse_expr(prec + 1)
            left = ast.BinOp(op, left, right)
        return left

    def parse_unary(self) -> ast.Expr:
        if self.at(TokType.MINUS):
            self.advance()
            return ast.UnaryOp("-", self.parse_unary())
        if self.at(TokType.PLUS):
            self.advance()
            return ast.UnaryOp("+", self.parse_unary())
        return self.parse_atom()

    def parse_atom(self) -> ast.Expr:
        t = self.peek()
        if t is None:
            self._error("expected an expression")

        if t.type == TokType.NUMBER:
            self.advance()
            if is_hex_number(t.text):
                return ast.HexColor(int(numeric_value(t.text)))
            return ast.Num(numeric_value(t.text))

        if t.type == TokType.ID:
            self.advance()
            return ast.Var(t.text)

        if t.type == TokType.LP:
            self.advance()
            if self.at(*_PSEUDOVAR_NAME) and self.peek(1) is not None and self.peek(1).type == TokType.RP:
                name_tok = self.advance()
                self.advance()  # RP
                return ast.Var(_PSEUDOVAR_NAME[name_tok.type])
            e = self.parse_expr()
            self.expect(TokType.RP)
            return e

        if t.type == TokType.FUNC1:
            self.advance()
            self.expect(TokType.LP)
            a = self.parse_expr()
            self.expect(TokType.RP)
            return ast.FuncCall(t.code, [a])

        if t.type == TokType.FUNC2:
            self.advance()
            self.expect(TokType.LP)
            a = self.parse_expr()
            self.expect(TokType.COMMA)
            b = self.parse_expr()
            self.expect(TokType.RP)
            return ast.FuncCall(t.code, [a, b])

        if t.type == TokType.DIST:
            self.advance()
            self.expect(TokType.LP)
            p1 = self.parse_position()
            self.expect(TokType.COMMA)
            p2 = self.parse_position()
            self.expect(TokType.RP)
            return ast.Dist(p1, p2)

        if t.type in _OBJECT_START:
            place = self.parse_place2()
            if self.at(TokType.DOT_XY):
                self.advance()
                coord = self.peek()
                if coord is not None and coord.type == TokType.ID and coord.text in ("x", "y"):
                    self.advance()
                    return ast.PlaceCoord(place, coord.text)
                self._error("expected 'x' or 'y' after '.'")
            if self.at(TokType.DOT_L):
                if isinstance(place, ast.ObjectEdge) and place.edge is None:
                    self.advance()
                    prop_tok = self.peek()
                    if prop_tok is None or prop_tok.type not in _DOTL_PROP_NAME:
                        self._error("expected a property name after '.'")
                    self.advance()
                    return ast.ObjectProp(place.obj, _DOTL_PROP_NAME[prop_tok.type])
                self._error("'.property' is not valid on an edge or vertex reference")
            self._error("expected '.x', '.y', or '.property' after an object reference")

        self._check_old_link_color()
        self._error("expected a number, variable, or expression")

    def _check_old_link_color(self) -> None:
        """A clearer error for `link` where a color goes: it was the
        prelude's hyperlink color until it became an attribute (issue #91)."""
        if self.at(TokType.LINK):
            self._error("'link' is an attribute, not a color: the hyperlink color is hlink")

    def parse_relexpr(self) -> ast.RelExpr:
        e = self.parse_expr()
        if self.at(TokType.PERCENT):
            self.advance()
            return ast.RelExpr(percent=e)
        return ast.RelExpr(abs=e)

    def parse_optrelexpr(self) -> ast.RelExpr:
        if self._starts_expr():
            return self.parse_relexpr()
        return ast.RelExpr()

    def parse_value(self) -> ast.Expr:
        """``value`` (ext): the right-hand side of an assignment -- a
        string, or a color value. A color name (e.g. ``fill red``) is an
        ordinary lowercase `ID`/`Var`, resolved against the prelude at
        evaluation time (docs/grammar.md, Colors); a bare `PLACENAME` is
        not special-cased as a color name (docs/spec.md SS2)."""
        if self.at(TokType.STRING):
            return ast.StrLit(unescape_string(self.advance().text))
        return self.parse_color_value()

    def parse_color_value(self) -> ast.Expr:
        """``color-value`` (ext): a color base, with an optional
        ``lighter``/``darker`` adjustment and an optional ``transparent``
        one, in either order. Also used directly wherever a
        plain number is just as valid a result (``boxwid = 1.2``) -- the
        distinction between "this holds a number" and "this holds a
        color" is made by what the expression evaluates to (a bare hex
        literal is a color, a decimal literal is a number), not by which
        grammar rule parsed it; see ast.HexColor."""
        base = self._parse_color_base()
        mods = [{TokType.LIGHTER: "lighter", TokType.DARKER: "darker"}, {TokType.TRANSPARENT: "transparent"}]
        while kind := next((names for names in mods if self.at(*names)), None):
            mods.remove(kind)
            op = kind[self.advance().type]
            amount = self.parse_expr()
            self.expect(TokType.PERCENT)
            base = ast.ColorMod(base, op, amount)
        return base

    def _parse_color_base(self) -> ast.Expr:
        if self.at(TokType.THEME):
            self.advance()
            slot_tok = self.expect(TokType.STRING)
            return ast.ThemeColor(unescape_string(slot_tok.text))
        if self.at(TokType.NOCOLOR):
            self.advance()
            return ast.NoColor()
        return self.parse_expr()

    # -- positions / places / objects ---------------------------------------

    def parse_position(self) -> ast.Position:
        # A leading '(' opens either a parenthesized position, `(A, B)`,
        # or an expression, `((1 + 1) / 2, 0)`: try the expression first,
        # as for any other position, and fall back on a failure.
        mark = self.i
        try:
            return self._parse_expr_led_position()
        except PikSyntaxError:
            self.i = mark
        if self.at(TokType.LP):
            return self._parse_paren_position()
        return self._parse_place_led_position()

    def _parse_paren_position(self) -> ast.Position:
        self.expect(TokType.LP)
        p1 = self.parse_position()
        if self.at(TokType.COMMA):
            self.advance()
            p2 = self.parse_position()
            self.expect(TokType.RP)
            return ast.XYFromPositions(p1, p2)
        self.expect(TokType.RP)
        return p1

    def _parse_expr_led_position(self) -> ast.Position:
        x = self.parse_expr()

        if self.at(TokType.COMMA):
            self.advance()
            y = self.parse_expr()
            return ast.Coord(x, y)

        if self.at(TokType.ABOVE):
            self.advance()
            return ast.DirectionOffset("above", x, self.parse_position())
        if self.at(TokType.BELOW):
            self.advance()
            return ast.DirectionOffset("below", x, self.parse_position())
        if self.at(TokType.LEFT):
            self.advance()
            self.expect(TokType.OF)
            return ast.DirectionOffset("left of", x, self.parse_position())
        if self.at(TokType.RIGHT):
            self.advance()
            self.expect(TokType.OF)
            return ast.DirectionOffset("right of", x, self.parse_position())

        # "expr ON HEADING ..." is intentionally not supported: "on" is not
        # a keyword.
        if self.at(TokType.HEADING):
            self.advance()
            if self._at_edge_of():
                edge = self.parse_edge()
                self.expect(TokType.OF)
                return ast.HeadingOffset(x, edge=edge, angle=None, base=self.parse_position())
            angle = self.parse_expr()
            self.expect(TokType.FROM)
            return ast.HeadingOffset(x, edge=None, angle=angle, base=self.parse_position())

        if self._at_edge_of():
            edge = self.parse_edge()
            self.expect(TokType.OF)
            return ast.HeadingOffset(x, edge=edge, angle=None, base=self.parse_position())

        if self.at(TokType.WAY):
            self.advance()
            self.expect(TokType.BETWEEN)
            p1 = self.parse_position()
            self.expect(TokType.AND)
            p2 = self.parse_position()
            return ast.Between(x, p1, p2)
        if self.at(TokType.BETWEEN):
            self.advance()
            p1 = self.parse_position()
            self.expect(TokType.AND)
            p2 = self.parse_position()
            return ast.Between(x, p1, p2)
        if self.at(TokType.OF):
            self.advance()
            self.expect(TokType.THE)
            self.expect(TokType.WAY)
            self.expect(TokType.BETWEEN)
            p1 = self.parse_position()
            self.expect(TokType.AND)
            p2 = self.parse_position()
            return ast.Between(x, p1, p2)
        if self.at(TokType.LT):
            self.advance()
            p1 = self.parse_position()
            self.expect(TokType.COMMA)
            p2 = self.parse_position()
            self.expect(TokType.GT)
            return ast.Between(x, p1, p2)

        self._error("expected a position expression after the leading number")

    def _parse_place_led_position(self) -> ast.Position:
        place = self.parse_place()
        if self.at(TokType.PLUS) or self.at(TokType.MINUS):
            op = "+" if self.at(TokType.PLUS) else "-"
            self.advance()
            if self.at(TokType.LP):
                self.advance()
                dx = self.parse_expr()
                self.expect(TokType.COMMA)
                dy = self.parse_expr()
                self.expect(TokType.RP)
            else:
                dx = self.parse_expr()
                self.expect(TokType.COMMA)
                dy = self.parse_expr()
            return ast.OffsetPosition(place, op, dx, dy)
        return ast.PlacePosition(place)

    def parse_place(self) -> ast.Place:
        if self._at_edge_of():
            mark = self.i
            edge = self.parse_edge()
            if self.at(TokType.OF):
                self.advance()
                return ast.ObjectEdge(self.parse_object(), edge)
            self.i = mark
        return self.parse_place2()

    def parse_place2(self) -> ast.Place:
        if self.at(TokType.NTH):
            mark = self.i
            n_tok = self.advance()
            if self.at(TokType.VERTEX):
                self.advance()
                self.expect(TokType.OF)
                return ast.NthVertex(nth_value(n_tok.text), self.parse_object())
            self.i = mark
        obj = self.parse_object()
        if self.at(TokType.DOT_E):
            self.advance()
            return ast.ObjectEdge(obj, self.parse_edge())
        return ast.ObjectEdge(obj, None)

    def parse_edge(self) -> str:
        t = self.peek()
        if t is None or (t.type not in _EDGE_TOKENS and not self._at_edge_name()):
            self._error("expected an edge name (n, s, e, w, top, bottom, start, end, center, ...)")
        self.advance()
        return t.edge

    def parse_object(self) -> ast.ObjectRef:
        n = self.parse_nth()
        if n is not None:
            if self.at(TokType.OF) or self.at(TokType.IN):
                self.advance()
                n.container = self.parse_object()
            return n
        return self.parse_objectname()

    def parse_nth(self) -> ast.NthRef | None:
        if self.at(TokType.NTH):
            n_tok = self.advance()
            ordv = nth_value(n_tok.text)
            neg = False
            if self.at(TokType.LAST):
                self.advance()
                neg = True
            if self.at(TokType.CLASSNAME):
                cn = self.advance().text
                return ast.NthRef(-ordv if neg else ordv, cn)
            self.expect(TokType.LB)
            self.expect(TokType.RB)
            return ast.NthRef(-ordv if neg else ordv, None)
        if self.at(TokType.LAST):
            self.advance()
            if self.at(TokType.CLASSNAME):
                cn = self.advance().text
                return ast.NthRef(-1, cn)
            if self.at(TokType.LB):
                self.advance()
                self.expect(TokType.RB)
                return ast.NthRef(-1, None)
            return ast.NthRef(-1, None)
        return None

    def parse_objectname(self) -> ast.ObjectRef:
        if self.at(TokType.THIS):
            self.advance()
            return ast.ThisRef()
        name = self.expect(TokType.PLACENAME).text
        path = [name]
        while self.at(TokType.DOT_U):
            self.advance()
            path.append(self.expect(TokType.PLACENAME).text)
        return ast.NameRef(path)


def _located(method):
    """`method`, which returns a tree node, recording where the node starts
    (ast.Where): at the token the method began at, unless a method it
    called already recorded it -- the one for its first part, which starts
    there too."""

    def located(self: Parser, *args, **kwargs):
        tok = self.peek()
        node = method(self, *args, **kwargs)
        if tok is not None and getattr(node, "where", ()) is None:
            node.where = ast.Where(tok.line, tok.pos, tok.file)
        return node

    return functools.wraps(method)(located)


# The methods that return a statement, an expression, a reference, a place,
# a position or an attribute, each whole from its first token.
for _name in (
    "parse_statement", "parse_basetype", "_parse_text", "_try_parse_attribute", "_parse_go_direction",
    "_parse_move_heading", "parse_expr", "parse_unary", "parse_atom", "parse_relexpr", "parse_optrelexpr",
    "parse_value", "parse_color_value", "_parse_color_base", "parse_position", "_parse_paren_position",
    "_parse_expr_led_position", "_parse_place_led_position", "parse_place", "parse_place2", "parse_object",
    "parse_nth", "parse_objectname",
):
    setattr(Parser, _name, _located(getattr(Parser, _name)))


def parse(
    text: str, base_dir: str = ".", include_paths: list[str] | None = None, file: str | None = None,
    path: str | None = None,
) -> ast.Document:
    """Parse diagram source text into a :class:`pikslide.pik.ast.Document` tree.

    `base_dir` is the source file's own directory (docs/spec.md SS3.6): an
    `include "path"` resolves against it first, then against each of
    `include_paths` in order (ext, for a future `--include-path`).

    `file` names the text for its errors and its nodes' `where`, when it
    isn't the main source: a template's settings file, say. None, the
    main source, is what a caller formats an error against.

    `path` is the file the text was read from, if any: an include passes
    it over, so that a diagram named dfd.pik includes pikslide's."""
    tokens, macros = expand_macros(text, base_dir, include_paths, file=file, path=path)
    doc = Parser(tokens).parse_document()
    doc.macros = macros
    doc.base_dir = base_dir
    return doc
