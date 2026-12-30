"""Render a resolved pik layout (:mod:`pikslide.pik.layout`) to a PowerPoint file.

Coordinates in a :class:`~pikslide.pik.layout.LayoutResult` are inches with
y pointing up; PowerPoint slides use EMU with y
pointing down from the top-left, so this module flips y and adds a margin
around the diagram's bounding box.

Shape-kind to PowerPoint mapping is necessarily approximate for `cylinder`
(python-pptx's autoshape set has no exact equivalent); see the per-kind
comments below.
"""

from __future__ import annotations

import copy
import functools
import io
import math
import os
import tempfile
import unicodedata
import zipfile
from dataclasses import dataclass
from typing import NamedTuple
from xml.sax.saxutils import quoteattr

from PIL import ImageFont
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.dml import MSO_LINE_DASH_STYLE, MSO_THEME_COLOR
from pptx.enum.shapes import MSO_CONNECTOR, MSO_SHAPE, MSO_SHAPE_TYPE, PP_PLACEHOLDER
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.opc.constants import RELATIONSHIP_TYPE as RT
from pptx.oxml import parse_xml
from pptx.oxml.ns import nsdecls, qn
from pptx.oxml.xmlchemy import OxmlElement
from pptx.parts.image import ImagePart
from pptx.util import Emu, Inches, Pt

from .fonts import (
    FontIndex, GlyphMetrics, ThemeFonts, glyph_coverage, glyph_metrics, installed_fonts, powerpoint_sees,
    theme_fonts_from_xml,
)
from .pik import ast
from .pik.ast import ListMark
from .pik.layout import (
    _FRAMED_TEXT_KINDS,
    LINE_LIKE,
    SHOW_JUMPS,
    Color,
    LayoutError,
    LayoutResult,
    LayoutWarning,
    Shape,
    _text_area_height,
    _text_area_width,
    _text_size_name,
    anchored_top,
    arc_control_point,
    arrowheads,
    assign_text_slots,
    callout_points,
    default_text_sizes,
    drawn_size,
    flatten_shapes,
    is_drawn,
    label_angle,
    line_points,
    list_indents,
    preset_of,
    rasterize_svg,
    resolve_layout,
    slide_number,
    slot_step,
    spline_curves,
    string_color,
    string_indents,
    string_link,
    turn,
    turn_about,
    wrapped_widths,
    written_links,
)
from .pik.overlap import TOLERANCE, find_overlaps
from .pik.preset_text_rects import ADJUST_VALUES

EMU_PER_INCH = 914400

# Where a font the deck asks for isn't installed here, "fit" measures with
# the first of these that is instead (and warns). A Noto Sans CJK file
# covers Latin *and* CJK, so it's tried first: a Latin-only substitute
# silently undersizes CJK text, its missing-glyph advances being far
# narrower than a real ideograph.
_MEASURE_FONT_CANDIDATES = [
    "/usr/share/fonts/opentype/noto/NotoSansCJK-Regular.ttc",
    "/usr/share/fonts/opentype/noto/NotoSansCJK-Regular.ttf",
    "/usr/share/fonts/truetype/noto/NotoSansCJK-Regular.ttc",
    "/System/Library/Fonts/Supplemental/NotoSansCJKjp-Regular.otf",
    "/usr/share/fonts/truetype/liberation/LiberationSans-Regular.ttf",
    "/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf",
    "/Library/Fonts/Arial.ttf",
    "/System/Library/Fonts/Supplemental/Arial.ttf",
    "C:\\Windows\\Fonts\\arial.ttf",
]

_LABEL_STEP_IN = 0.10  # how far a label shifts per above/below slot step at the medium size -- see _SLOT_STEP

# How far apart PowerPoint sets the lines of a paragraph at single line
# spacing, as a multiple of the text size: 1.2, whatever the font --
# checked by rendering four lines at 9, 12 and 18 pt in Calibri, Aptos,
# Arial, Meiryo, Yu Gothic, BIZ UDPGothic, MS PGothic and Noto Sans JP
# (the font's own ascent, descent and line gap don't come into it). The
# writer sets single spacing on every paragraph explicitly, so a
# template's own default line spacing can't change it either.
_LINE_PITCH = 1.2


# The bullets of a list: each its font, its character and its size, in
# percent of its text's. Those of PowerPoint's own Bullets menu, but for
# the round and square ones (issue #122): the menu's are too small, sit
# too low (its hollow circle is Courier New's letter o) or have a shadow
# (its hollow square). These are drawn about as big as each other, at the
# middle of the text.
_BULLETS = {
    "": ("Wingdings", "l", 80), "circle": ("Wingdings", "\u00a1", 70), "square": ("Wingdings", "n", 80),
    "box": ("Wingdings", "o", 70), "diamond": ("Wingdings", "v", 80), "arrow": ("Wingdings", "\u00d8", 80),
    "check": ("Wingdings", "\u00fc", 80),
}
# The schemes of PowerPoint's own Numbering menu.
_NUMBERS = {
    "": "arabicPeriod", "paren": "arabicParenR", "circled": "circleNumDbPlain", "alpha": "alphaLcPeriod",
    "roman": "romanLcPeriod",
}


def _find_measure_font() -> str | None:
    for path in _MEASURE_FONT_CANDIDATES:
        if os.path.exists(path):
            return path
    return None


# Measuring at this many times the point size, in pixels, keeps Pillow's
# whole-pixel font sizes (10.5pt) and rounding from skewing the widths.
_MEASURE_SCALE = 8


def _is_east_asian(ch: str) -> bool:
    """Whether PowerPoint draws `ch` with a run's East Asian font rather
    than its Latin one: CJK ideographs, kana, Hangul, CJK punctuation and
    full-width forms."""
    o = ord(ch)
    return (
        0x1100 <= o <= 0x11FF
        or 0x2E80 <= o <= 0x9FFF
        or 0xA960 <= o <= 0xA97F
        or 0xAC00 <= o <= 0xD7FF
        or 0xF900 <= o <= 0xFAFF
        or 0xFE30 <= o <= 0xFE4F
        or 0xFF00 <= o <= 0xFFEF
        or 0x20000 <= o <= 0x3FFFF
    )


def _script_runs(text: str) -> list[tuple[bool, str]]:
    """`text` split into runs of East Asian and other characters."""
    runs: list[tuple[bool, str]] = []
    for ch in text:
        ea = _is_east_asian(ch)
        if runs and runs[-1][0] == ea:
            runs[-1] = (ea, runs[-1][1] + ch)
        else:
            runs.append((ea, ch))
    return runs


#: The language of East Asian text with no kana or Hangul, where the
#: `lang` variable doesn't say (docs/spec.md SS3.3).
DEFAULT_LANG = "ja-JP"


def _is_hangul(ch: str) -> bool:
    o = ord(ch)
    return 0x1100 <= o <= 0x11FF or 0x3130 <= o <= 0x318F or 0xA960 <= o <= 0xA97F or 0xAC00 <= o <= 0xD7FF


def _is_kana(ch: str) -> bool:
    o = ord(ch)
    return 0x3040 <= o <= 0x30FF or 0x31F0 <= o <= 0x31FF or 0xFF66 <= o <= 0xFF9F


def text_language(text: str, lang: str = DEFAULT_LANG) -> str | None:
    """The language a run of `text` is marked as (`lang`, docs/spec.md
    SS3.3), by its script: with Hangul, Korean; with kana, Japanese; any
    other East Asian text -- Han alone, say -- `lang`, the `lang`
    variable's. None for text with no East Asian character, which is left
    unmarked."""
    if not any(_is_east_asian(ch) for ch in text):
        return None
    if any(_is_hangul(ch) for ch in text):
        return "ko-KR"
    if any(_is_kana(ch) for ch in text):
        return "ja-JP"
    return lang or DEFAULT_LANG


def _language_script(language: str) -> str:
    """The theme script (fonts.EAST_ASIAN_SCRIPTS) whose East Asian font
    PowerPoint sets text in `language` in: Korean, Hang; Chinese, Hant
    for Taiwan, Hong Kong and Macao or a `Hant` tag, else Hans; Japanese,
    and anything else, Jpan."""
    primary, _, rest = language.lower().partition("-")
    if primary == "ko":
        return "Hang"
    if primary == "zh":
        return "Hant" if rest.split("-")[0] in ("hant", "tw", "hk", "mo") else "Hans"
    return "Jpan"


def default_theme_fonts() -> ThemeFonts:
    """The built-in Office theme's fonts: python-pptx's default template,
    what write_pptx() starts a deck from."""
    prs = Presentation()
    return _master_theme_fonts(prs.slide_masters[0])


def _master_theme_fonts(master) -> ThemeFonts:
    return theme_fonts_from_xml(_master_theme_xml(master))


def _master_theme_xml(master) -> bytes:
    return master.part.part_related_by(RT.THEME).blob


# A text frame's insets, as `bodyPr` names them, and the variable each
# pair sets.
_INSET_VARIABLES = {"margin": ("lIns", "rIns"), "vmargin": ("tIns", "bIns")}


def template_defaults_from_xml(theme_xml: bytes) -> dict[str, float]:
    """The variables a template's theme sets for a diagram (docs/spec.md
    SS3.8): its default shape's (`objectDefaults/spDef`, what PowerPoint
    calls "Set as Default Shape") text insets, `margin` from the left and
    right ones and `vmargin` from the top and bottom ones, in inches.

    PowerPoint itself uses these only for a shape inserted from its own
    UI, never for one already in the file, so they take effect only if
    pikslide reads them. Only insets written there count: one left out is
    not set, rather than PowerPoint's own default, and a theme style a
    shape refers to (`lnRef` and the like) is not followed. When a pair's
    two sides differ, the larger one is used, so text is never closer to
    an edge than the template has it."""
    body_pr = parse_xml(theme_xml).find(f"{qn('a:objectDefaults')}/{qn('a:spDef')}/{qn('a:bodyPr')}")
    if body_pr is None:
        return {}
    defaults = {}
    for name, sides in _INSET_VARIABLES.items():
        given = [int(body_pr.get(side)) for side in sides if body_pr.get(side) is not None]
        if given:
            defaults[name] = max(given) / EMU_PER_INCH
    return defaults


def default_theme_colors() -> dict[str, int]:
    """The built-in Office theme's colors as RGB, keyed by the slot names a
    shape refers to them with (`tx1`, `bg1`, `accent1`, ...; mapped onto the
    theme's `dk1`/`lt1`/... by the master's `<p:clrMap>`). Only to show what
    a theme color looks like with no --template (pikslide --help), and for
    --renderer direct to draw it: a deck itself keeps theme colors
    symbolic (docs/spec.md SS3.3)."""
    return _master_theme_colors(Presentation().slide_masters[0])


def _master_theme_colors(master) -> dict[str, int]:
    """default_theme_colors(), of `master`'s theme."""
    scheme = parse_xml(master.part.part_related_by(RT.THEME).blob).find(".//" + qn("a:clrScheme"))
    rgb = {}
    for slot in scheme:  # <a:dk1><a:sysClr val="windowText" lastClr=.../>, <a:accent1><a:srgbClr val=.../>
        color = slot[0]
        rgb[slot.tag.rsplit("}", 1)[1]] = int(color.get("lastClr") or color.get("val"), 16)
    clr_map = master._element.find(qn("p:clrMap"))
    return {ref: rgb[clr_map.get(ref, ref)] for ref in _MSO_THEME_COLOR}


class FontRun(NamedTuple):
    """Text in one font, as PilFontMetrics.run_fonts() gives it."""

    text: str
    font: ImageFont.FreeTypeFont
    face: tuple[str, int] | None
    """The font's file and index; None for Pillow's own."""
    embolden: bool
    """Bold asked for, of a font with no bold face: PowerPoint draws it
    emboldened."""
    glyphs: GlyphMetrics | None = None
    """How far the font's glyphs advance, as PowerPoint sets them (issue
    #49); None where Pillow sets the text instead: in its own font, one
    that can't be read, or text that needs shaping (_needs_shaping())."""
    kern: bool = False
    """Whether it's kerned: Latin text at the deck's kerning size or more."""

    def advances(self, text: str | None = None) -> list[float] | None:
        """How far each character of `text` (the run's own, unless given)
        advances, in the font's pixels; None where Pillow sets it whole."""
        text = self.text if text is None else text
        if self.glyphs is None:
            return None
        return [a * self.font.size for a in self.glyphs.advances(text, self.kern)]

    def length(self, text: str | None = None) -> float:
        """How wide `text` (the run's own, unless given) is, in the font's
        pixels."""
        text = self.text if text is None else text
        advances = self.advances(text)
        return sum(advances) if advances is not None else self.font.getlength(text)

    def vertical_advances(self, text: str | None = None) -> list[float] | None:
        """How far each character of `text` (the run's own, unless given)
        advances set upright in a column, in the font's pixels; None where
        Pillow sets it whole."""
        text = self.text if text is None else text
        if self.glyphs is None:
            return None
        return [a * self.font.size for a in self.glyphs.vertical_advances(text)]

    def column_length(self, text: str | None = None) -> float:
        """How far `text` (the run's own, unless given) advances down a
        column of vertical text, in the font's pixels: upright if East
        Asian, turned otherwise."""
        text = self.text if text is None else text
        if not text:
            return 0.0
        if not _is_east_asian(text[0]):
            return self.length(text)
        advances = self.vertical_advances(text)
        return sum(advances) if advances is not None else vertical_advance(self.font, text)


# Japanese line breaking (kinsoku, JIS X 4051), as PowerPoint does it:
# what can't start a line stays with the character before it (checked:
# 「業務フロー」 breaks before ロ, not before ー), and what can't end one
# goes on to the next. A Latin mark right after an East Asian character
# can't start a line either (checked: は.pik breaks before は).
_NO_LINE_START = set("、。，．・：；？！ー‐－～〜」』）】〕〉》｝］’”ゝゞヽヾ々〻"
                     "ぁぃぅぇぉっゃゅょゎゕゖァィゥェォッャュョヮヵヶ"
                     "!),.:;?]}%％℃°")
_NO_LINE_END = set("「『（【〔〈《｛［‘“([{$＄￥")
# What hangs past the end of a line it doesn't fit on, one to a line, with
# `hangingPunct`, PowerPoint's default (issue #115, checked).
_HANGING = set("、。，．,.")


def _wrap(runs: list[FontRun], width: float, measure=None, first: float | None = None) -> list[list[FontRun]]:
    """`runs` broken into lines no wider than `width` pixels where
    PowerPoint would break them: after a space or a hyphen, or between
    East Asian characters but as Japanese line breaking allows (_NO_LINE_START,
    _NO_LINE_END), a last comma or full stop hanging past the end
    (_HANGING), or else anywhere in what is too long for a line of its
    own. `measure(run, text)` gives a piece's length: its width, unless
    given (a column's length, for vertical text). `first` is the first
    line's width, where it isn't the others' (a list's item)."""
    pieces: list[FontRun] = []
    for run in runs:
        word = ""
        for ch in run.text:
            if _is_east_asian(ch):
                if word:
                    pieces.append(run._replace(text=word))
                    word = ""
                pieces.append(run._replace(text=ch))
            else:
                word += ch
                if ch in " -–—":
                    pieces.append(run._replace(text=word))
                    word = ""
        if word:
            pieces.append(run._replace(text=word))

    def length(piece: FontRun, text: str | None = None) -> float:
        text = piece.text if text is None else text
        return measure(piece, text) if measure else piece.length(text)

    # What no line breaks within.
    clusters: list[list[FontRun]] = []
    for piece in pieces:
        before = clusters[-1][-1].text[-1:] if clusters else ""
        if before and before != " " and (
                piece.text == " " or piece.text[:1] in _NO_LINE_START or before in _NO_LINE_END):
            clusters[-1].append(piece)
        else:
            clusters.append([piece])

    lines: list[list[FontRun]] = [[]]

    def room() -> float:
        return (first if first is not None and len(lines) == 1 else width) + 1e-6

    used = 0.0
    for cluster in clusters:
        # How much of the line it takes up: not a space at its end, nor a
        # mark that hangs, after an East Asian character.
        solid = cluster[:-1] if len(cluster) > 1 and cluster[-1].text == " " else cluster
        *head, last = solid
        text = last.text.rstrip(" ")
        needed = sum(length(piece) for piece in head)
        if not (head and text in _HANGING):
            needed += length(last, text)
        if lines[-1] and used + needed > room():
            lines.append([])
            used = 0.0
        if needed <= room():
            lines[-1] += cluster
            used += sum(length(piece) for piece in cluster)
            continue
        # Too long for a line of its own: as much on each as fits, and a
        # mark that hangs.
        for piece in cluster:
            rest = piece.text
            while rest:
                stem = rest.rstrip(" ")
                n = next((k for k in range(len(stem), 0, -1) if used + length(piece, stem[:k]) <= room()), 0)
                if n == len(stem):
                    n = len(rest)
                elif n + 1 == len(stem) and stem[n] in _HANGING and (n or lines[-1]) and used <= room():
                    n += 1
                elif n == 0 and not lines[-1]:
                    n = 1
                if n:
                    lines[-1].append(piece._replace(text=rest[:n]))
                    used += length(piece, rest[:n])
                rest = rest[n:]
                if rest:
                    lines.append([])
                    used = 0.0
    out = []
    for line in lines:
        if line:
            *head, last = line
            out.append(head + [last._replace(text=last.text.rstrip(" "))])
    return out or [[]]


def _needs_shaping(text: str) -> bool:
    """Whether `text` is in a script whose characters change with their
    neighbours -- right to left, or with combining marks (Arabic, Hebrew,
    the Indic scripts, Thai) -- which Pillow sets whole, through raqm where
    it has it, rather than pikslide character by character."""
    return any(unicodedata.bidirectional(ch) in ("R", "AL", "AN") or unicodedata.category(ch) in ("Mn", "Mc", "Me")
               for ch in text)


@functools.lru_cache(maxsize=1)
def default_kern_from() -> float:
    """The built-in Office theme's kerning size (master_kern_from())."""
    return master_kern_from(Presentation().slide_masters[0])


def master_kern_from(master) -> float:
    """The text size, in points, from which PowerPoint kerns a diagram's
    text on a slide of `master` (issue #49): the `kern` of the
    presentation's default text style, else of the master's text style
    for shapes (`otherStyle`), in hundredths of a point -- 12pt in the
    built-in template; with neither, every size."""
    styles = (master.part.package.presentation_part._element.find(qn("p:defaultTextStyle")),
              master._element.find(f"{qn('p:txStyles')}/{qn('p:otherStyle')}"))
    for style in styles:
        rpr = style.find(f"{qn('a:lvl1pPr')}/{qn('a:defRPr')}") if style is not None else None
        if rpr is not None and rpr.get("kern") is not None:
            return int(rpr.get("kern")) / 100
    return 0.0


class PilFontMetrics:
    """A pikslide.pik.layout.FontMetrics that measures with the fonts the
    deck will actually be drawn in (docs/spec.md SS3.3): the object's
    `typeface`, else the theme's body font (its heading font for `major`)
    -- the Latin one for Latin text and the East Asian one for CJK, as
    PowerPoint picks per character -- in the bold/italic face the flags
    ask for. Each is looked up among this machine's installed fonts
    (pikslide.fonts); one that isn't installed is measured with a
    substitute instead (_MEASURE_FONT_CANDIDATES), or with none of those
    either, Pillow's own font, and named in `.missing`.

    Text is set as PowerPoint sets it (issue #49), the same with raqm or
    without: each glyph's own advance, the kerning of Latin text at
    `kern_from` points (the deck's, master_kern_from()) and more, no
    ligatures (fonts.GlyphMetrics).
    """

    def __init__(
        self,
        text_sizes: dict[str, float] | None = None,
        theme_fonts: ThemeFonts | None = None,
        font_index: FontIndex | None = None,
        kern_from: float | None = None,
    ):
        # inches, keyed "small"/"medium"/"large" -- docs/spec.md SS3.3/SS3.7.
        self._text_sizes = text_sizes if text_sizes is not None else default_text_sizes()
        self._theme_fonts = theme_fonts if theme_fonts is not None else default_theme_fonts()
        self._index = font_index if font_index is not None else installed_fonts()
        self.kern_from = kern_from if kern_from is not None else default_kern_from()
        self.substitute = _find_measure_font()
        self._cache: dict[tuple, ImageFont.FreeTypeFont] = {}
        self._faces: dict[tuple, tuple[str, int] | None] = {}
        self._mark_fonts: dict[tuple, tuple | None] = {}
        self._coverage: dict[tuple[str, int], frozenset[int]] = {}
        self.missing: set[str] = set()
        """Family names asked for but not installed here."""
        self.unseen: set[str] = set()
        """Family names installed here only where PowerPoint doesn't draw
        with them (fonts.powerpoint_sees()): under WSL, in WSL's own font
        directories rather than Windows'."""

    def _size_pt(self, flags: list[str], text_sizes: dict[str, float] | None) -> float:
        # An explicit override (a specific object's own Shape.text_sizes,
        # docs/spec.md SS3.3, ext) takes precedence over this instance's
        # own default, so measuring an already-placed "fit" object can't
        # be skewed by a `medium`/etc. override later in the document.
        sizes = text_sizes if text_sizes is not None else self._text_sizes
        medium = sizes.get("medium", 10.5 / 72.0)
        inches = sizes.get(_text_size_name(flags), medium)
        return inches * 72.0

    def _families(self, flags: list[str], typeface: str, text: str, lang: str) -> tuple[str, str]:
        """The Latin and East Asian families `text` is set in: `typeface`
        for both, else the theme's, the East Asian one that for the script
        of the text's language (text_language()), as PowerPoint picks it."""
        if typeface:
            return typeface, typeface
        t = self._theme_fonts
        major = "major" in flags
        latin = t.major_latin if major else t.minor_latin
        script = _language_script(text_language(text, lang) or DEFAULT_LANG)
        return latin, t.east_asian(major, script) or latin

    def _font(self, family: str, bold: bool, italic: bool, size_px: int) -> ImageFont.FreeTypeFont:
        key = (family, bold, italic, size_px)
        if key not in self._cache:
            face = self._index.find(family, bold, italic) if family else None
            if face is not None:
                font = ImageFont.truetype(face.path, size_px, index=face.index)
                self._faces[key] = (face.path, face.index)
                if not powerpoint_sees(face.path):
                    self.unseen.add(family)
            else:
                if family:
                    self.missing.add(family)
                if self.substitute:
                    font = ImageFont.truetype(self.substitute, size_px)
                    self._faces[key] = (self.substitute, 0)
                else:
                    # No font file at all on this machine, as in a bare
                    # container: Pillow's own (Latin only), so that text is
                    # still measured, and drawn by --renderer direct.
                    font = ImageFont.load_default(size_px)
                    self._faces[key] = None
            self._cache[key] = font
        return self._cache[key]

    def _runs(self, text: str, flags: list[str], text_sizes: dict[str, float] | None, typeface: str, size_px: int,
              lang: str) -> list[FontRun]:
        """`text` in runs of East Asian and other characters, each in the
        font it's set in at `size_px` pixels to the em."""
        latin, ea = self._families(flags, typeface, text, lang)
        bold, italic = "bold" in flags, "italic" in flags
        kern = self._size_pt(flags, text_sizes) >= self.kern_from
        out = []
        for is_ea, run in _script_runs(text):
            family = ea if is_ea else latin
            font = self._font(family, bold, italic, size_px)
            face = self._faces[(family, bold, italic, size_px)]
            found = self._index.find(family, bold, italic) if family else None
            embolden = bold and not (found.bold if found is not None else False)
            glyphs = glyph_metrics(*face) if face is not None and not _needs_shaping(run) else None
            out.append(FontRun(run, font, face, embolden, glyphs, kern and not is_ea))
        return out

    def line_faces(self, text: str, flags: list[str], typeface: str, size_px: int,
                   lang: str = DEFAULT_LANG) -> set[tuple[str, int]]:
        """The fonts (file and index) PowerPoint sets the lines of `text` by,
        where their baseline goes: its Latin font, and for text with East
        Asian characters in it, marked with their language
        (text_language()), its East Asian font too, though a line may have
        characters in only one of them (issue #51, checked)."""
        latin, ea = self._families(flags, typeface, text, lang)
        bold, italic = "bold" in flags, "italic" in flags
        out = set()
        for family in [latin, ea] if text_language(text, lang) else [latin]:
            self._font(family, bold, italic, size_px)
            face = self._faces[(family, bold, italic, size_px)]
            if face is not None:
                out.add(face)
        return out

    def run_fonts(
        self, text: str, flags: list[str], text_sizes: dict[str, float] | None, typeface: str, size_px: int,
        lang: str = DEFAULT_LANG,
    ) -> list[FontRun]:
        """`text` in runs, each with the font it's drawn in at `size_px`
        pixels to the em, as text_width() measures it: for --renderer
        direct to draw text where `fit` made room for it."""
        return self._runs(text, flags, text_sizes, typeface, size_px, lang)

    def missing_glyphs(
        self, text: str, flags: list[str], typeface: str, lang: str = DEFAULT_LANG
    ) -> list[tuple[str, str]]:
        """The characters of `text` its fonts have no glyph for, by family:
        PowerPoint draws them in another font, which `fit` can't measure.
        A family not installed here, measured with a substitute, is not
        looked at: that is a warning of its own."""
        latin, ea = self._families(flags, typeface, text, lang)
        bold, italic = "bold" in flags, "italic" in flags
        out: dict[str, str] = {}
        for is_ea, run in _script_runs(text):
            family = ea if is_ea else latin
            face = self._index.find(family, bold, italic) if family else None
            if face is None or face.path == self.substitute:
                continue
            key = (face.path, face.index)
            if key not in self._coverage:
                self._coverage[key] = glyph_coverage(*key)
            coverage = self._coverage[key]
            lacking = "".join(ch for ch in run if not ch.isspace() and ord(ch) not in coverage)
            if lacking and coverage:
                out[family] = out.get(family, "") + lacking
        return list(out.items())

    def size_pt(self, flags: list[str], text_sizes: dict[str, float] | None = None) -> float:
        """The size, in points, `flags` set text in."""
        return self._size_pt(flags, text_sizes)

    def text_width(
        self, text: str, flags: list[str] = (), text_sizes: dict[str, float] | None = None, typeface: str = "",
        lang: str = DEFAULT_LANG,
    ) -> float:
        size_px = max(1, round(self._size_pt(flags, text_sizes) * _MEASURE_SCALE))
        px = sum(run.length() for run in self._runs(text, flags, text_sizes, typeface, size_px, lang))
        return px / _MEASURE_SCALE / 72.0

    def line_widths(
        self, text: str, flags: list[str], text_sizes: dict[str, float] | None, typeface: str, lang: str,
        width: float, first: float | None = None,
    ) -> list[float]:
        """How wide, in inches, each line of `text` is, broken where
        PowerPoint breaks it (_wrap()) in a text area `width` inches wide
        (`wrap`, issue #115), or `first` for the first line."""
        size_pt = self._size_pt(flags, text_sizes)
        size_px = max(1, round(size_pt * _MEASURE_SCALE))
        em = size_px / size_pt * 72.0  # pixels to the inch, at a whole size_px
        runs = self._runs(text, flags, text_sizes, typeface, size_px, lang)
        return [sum(run.length() for run in line) / em 
                for line in _wrap(runs, width * em, first=None if first is None else first * em)]

    def _mark_font(self, family: str, bold: bool, italic: bool, size_px: int) -> tuple | None:
        """The font of `family` a list's marks are drawn in, its file and
        index, and whether it is to be emboldened; None if it isn't
        installed. That is no reason for a warning, as a text's is: the
        marks alone are drawn in it."""
        key = (family, bold, italic, size_px)
        if key not in self._mark_fonts:
            face = self._index.find(family, bold, italic) if family else None
            self._mark_fonts[key] = None if face is None else (
                ImageFont.truetype(face.path, size_px, index=face.index,
                                   encoding="symb" if family == "Wingdings" else ""),
                (face.path, face.index), bold and not face.bold)
        return self._mark_fonts[key]

    def mark_run(self, mark: ListMark, label: str, text: str, flags: list[str], typeface: str, size_px: int,
                 lang: str = DEFAULT_LANG) -> FontRun | None:
        """The mark of a list's item `text` as drawn, `label` being its
        text (layout.StringIndent.mark): a number bold or italic as the
        item is, a bullet neither (checked). None for a bullet whose font
        isn't installed here, which --renderer direct draws a stand-in for."""
        if mark.kind == "bullet":
            family, char, percent = _BULLETS[mark.style]
            found = self._mark_font(family, False, False, max(1, round(size_px * percent / 100)))
            return FontRun(char, *found) if found is not None else None
        bold, italic = "bold" in flags, "italic" in flags
        family, ea = self._families(["major"], typeface, text, lang)
        found = self._mark_font(family, bold, italic, size_px)
        if mark.style == "circled" and not typeface:
            # In the theme's East Asian font, if it names one, or if the
            # item is East Asian text; else in its Latin one, or, where
            # that has no circled digits, another (checked).
            if (self._theme_fonts.major_ea or text_language(text, lang) is not None
                    or found is None or ord(label[0]) not in glyph_coverage(*found[1])):
                found = self._mark_font(ea, bold, italic, size_px) or found
        if found is None:
            path = self.substitute
            found = (ImageFont.truetype(path, size_px) if path else ImageFont.load_default(size_px),
                     (path, 0) if path else None, bold)
        return FontRun(label, *found)

    def mark_width(self, mark: ListMark, label: str, text: str, flags: list[str],
                   text_sizes: dict[str, float] | None, typeface: str, lang: str = DEFAULT_LANG) -> float:
        """How wide, in inches, a number of a list is (mark_run())."""
        size_pt = self._size_pt(flags, text_sizes)
        size_px = max(1, round(size_pt * _MEASURE_SCALE))
        run = self.mark_run(mark, label, text, flags, typeface, size_px, lang)
        assert run is not None
        return run.length() * size_pt / size_px / 72.0

    def line_height(self, flags: list[str] = (), text_sizes: dict[str, float] | None = None) -> float:
        return _LINE_PITCH * self._size_pt(flags, text_sizes) / 72.0

    def column_length(
        self, text: str, flags: list[str] = (), text_sizes: dict[str, float] | None = None, typeface: str = "",
        lang: str = DEFAULT_LANG,
    ) -> float:
        """Length, in inches, of `text` set vertically (`vertical`, issue
        #36): an East Asian character's vertical advance, in its vertical
        form, and any other's width, turned a quarter."""
        size_px = max(1, round(self._size_pt(flags, text_sizes) * _MEASURE_SCALE))
        px = sum(run.column_length() for run in self._runs(text, flags, text_sizes, typeface, size_px, lang))
        return px / _MEASURE_SCALE / 72.0


def vertical_advance(font: ImageFont.FreeTypeFont, text: str) -> float:
    """How far `text`, East Asian, advances set vertically, in `font`'s
    pixels, where Pillow sets it (FontRun.glyphs is None): its vertical
    metrics, through raqm, or where that can't, a square to each
    character."""
    try:
        return font.getlength(text, direction="ttb")
    except (KeyError, ValueError, OSError, TypeError):
        return len(text) * font.size


def resolve_for_pptx(
    doc: ast.Document,
    base_dir: str = ".",
    settings_text: str | None = None,
    settings_base_dir: str = ".",
    template_path: str | None = None,
    layout_name: str | None = None,
    font_index: FontIndex | None = None,
    own_slide: bool = True,
    settings_file: str = "<settings>",
) -> LayoutResult:
    """resolve_layout(), measuring "fit" text with the fonts the deck
    will actually be drawn in (PilFontMetrics), so objects are sized to
    what write_pptx()/write_pptx_from_template() will draw. Text sizes
    come from the prelude's own small/medium/large (docs/spec.md SS3.7),
    not a caller-supplied constant; the writer then reads the *same* sizes
    back from the returned LayoutResult, so the two always agree.

    The theme is `template_path`'s -- that of the master owning the slide
    layout `layout_name` (--layout), or else the settings file's `layout`
    (docs/spec.md SS3.8) -- or the built-in Office theme with no template.
    A font the deck asks for that isn't installed is reported in the
    result's `warnings`. That theme's default shape also gives `margin`
    and `vmargin` their values (template_defaults_from_xml()), over the
    prelude's and under the settings file's. Objects, text and lines that
    overlap (pikslide.pik.overlap) are warnings, and so are a diagram
    bigger than the content area it goes in (_content_area()) and one on
    a placeholder the slide keeps (_on_kept_placeholders()), unless
    `own_slide` is false: the diagram doesn't go on a slide of its own,
    made from the template, but where render_into()'s caller puts it.

    `base_dir` is the source file's own directory, against which an
    `image` object's path resolves (docs/spec.md SS3.5). `settings_text`/
    `settings_base_dir`/`settings_file` are a template's settings file
    (docs/spec.md SS3.8), if any, and its path -- see find_settings_file()."""
    settings = {"settings_text": settings_text, "settings_base_dir": settings_base_dir, "settings_file": settings_file}
    if template_path is None:
        metrics = PilFontMetrics(theme_fonts=default_theme_fonts(), font_index=font_index)
        result = resolve_layout(doc, metrics=metrics, base_dir=base_dir, **settings)
        result.warnings += find_overlaps(flatten_shapes(result.shapes), lambda s: _text_outlines(s, metrics))
    else:
        if layout_name is None:
            # `layout` can only be set by the prelude or the settings file,
            # never the program, so resolving those alone gives its value.
            layout_name = resolve_layout(ast.Document(statements=[]), **settings).layout_name
        prs, tmp_path = _open_template_base(template_path)
        try:
            layout = _resolve_template_layout(prs, layout_name)
            master = layout.slide_master
            metrics = PilFontMetrics(theme_fonts=_master_theme_fonts(master), font_index=font_index,
                                     kern_from=master_kern_from(master))
            result = resolve_layout(
                doc, metrics=metrics, base_dir=base_dir, **settings,
                template_defaults=template_defaults_from_xml(_master_theme_xml(master)),
            )
            result.warnings += find_overlaps(flatten_shapes(result.shapes), lambda s: _text_outlines(s, metrics))
            if own_slide:
                result.warnings += _content_area_overflow(prs, layout, result)
                result.warnings += _on_kept_placeholders(prs, layout, layout_name, result, metrics)
        finally:
            if tmp_path is not None:
                os.remove(tmp_path)
    result.warnings += _glyph_warnings(flatten_shapes(result.shapes), metrics)
    result.stand_ins += [
        f"font not installed in Windows: {family}; `fit` measured it, but PowerPoint draws another font in its "
        f"place (install it in Windows)" for family in sorted(metrics.unseen)
    ]
    substitute = os.path.basename(metrics.substitute) if metrics.substitute else "Pillow's own font (Latin only)"
    result.stand_ins += [
        f"font not installed: {family}; `fit` measured it with {substitute} instead "
        f"(pikslide --install-font installs one)" for family in sorted(metrics.missing)
    ]
    return result


def _glyph_warnings(shapes: list[Shape], metrics: PilFontMetrics) -> list[LayoutWarning]:
    """A warning for each font with no glyphs for some of the text set in
    it (Arial, for Japanese), naming the objects: PowerPoint draws those
    characters in another font, which `fit` can't measure, and
    --renderer direct shows them as boxes."""
    found: dict[str, tuple[list[str], list[str]]] = {}
    for shape in shapes:
        for text, flags in shape.texts:
            for family, _lacking in metrics.missing_glyphs(text, flags, shape.typeface, shape.lang):
                names, texts = found.setdefault(family, ([], []))
                if shape.name not in names:
                    names.append(shape.name or "")
                if text not in texts:
                    texts.append(text)
    warnings = []
    for family, (names, texts) in found.items():
        quoted = ", ".join(f'"{t}"' for t in texts[:2]) + (f" and {len(texts) - 2} more" if len(texts) > 2 else "")
        warnings.append(LayoutWarning(
            f"{family} has no glyphs for some of {quoted}: PowerPoint draws them in another font, which `fit` "
            f"can't measure; set them in a font that has them", tuple(names)))
    return warnings


def _font_size(flags: list[str], text_sizes: dict[str, float]) -> Pt:
    medium = text_sizes.get("medium", 10.5 / 72.0)
    inches = text_sizes.get(_text_size_name(flags), medium)
    return Pt(inches * 72.0)


def _rgb(value: int) -> RGBColor:
    v = value & 0xFFFFFF
    return RGBColor((v >> 16) & 0xFF, (v >> 8) & 0xFF, v & 0xFF)


# docs/spec.md SS3.3: a Color's theme_slot is one of these OOXML schemeClr
# reference names (see pik.layout.THEME_SLOTS for the full explanation of
# why these, and not dk1/lt1/dk2/lt2, are the ones a shape can reference).
_MSO_THEME_COLOR = {
    "tx1": MSO_THEME_COLOR.TEXT_1, "bg1": MSO_THEME_COLOR.BACKGROUND_1,
    "tx2": MSO_THEME_COLOR.TEXT_2, "bg2": MSO_THEME_COLOR.BACKGROUND_2,
    "accent1": MSO_THEME_COLOR.ACCENT_1, "accent2": MSO_THEME_COLOR.ACCENT_2,
    "accent3": MSO_THEME_COLOR.ACCENT_3, "accent4": MSO_THEME_COLOR.ACCENT_4,
    "accent5": MSO_THEME_COLOR.ACCENT_5, "accent6": MSO_THEME_COLOR.ACCENT_6,
    "hlink": MSO_THEME_COLOR.HYPERLINK, "folHlink": MSO_THEME_COLOR.FOLLOWED_HYPERLINK,
}


def _brightness(color: Color) -> float:
    """The python-pptx `ColorFormat.brightness` (-1..1) that reproduces a
    Color's lum_mod/lum_off (checked: brightness > 0 writes lumMod=
    (1-b)*100000/lumOff=b*100000, matching "Lighter N%"; brightness < 0
    writes lumMod=(1+b)*100000 alone, matching "Darker N%")."""
    if color.lum_off > 0:
        return color.lum_off
    if color.lum_mod < 1.0:
        return color.lum_mod - 1.0
    return 0.0


def _apply_color(color_format, color: Color) -> None:
    """Set a python-pptx ColorFormat (`fill.fore_color`, `line.color`, or
    `font.color` -- the same API for all three, checked) from a Color: a
    theme color is written as `schemeClr` (never resolved to RGB, so it
    stays linked to whatever theme the diagram lands in), an RGB color as
    `srgbClr`; `lighter`/`darker` apply to either the same way."""
    if color.theme_slot is not None:
        color_format.theme_color = _MSO_THEME_COLOR[color.theme_slot]
    else:
        color_format.rgb = _rgb(color.rgb or 0)
    b = _brightness(color)
    if b != 0.0:
        color_format.brightness = b


def _apply_fill(fill_format, color: Color) -> None:
    """Fill with `color`, `transparent` too (issue #119): the `a:alpha` that
    PowerPoint's own Transparency writes, which python-pptx has no API
    for, after the brightness's transforms."""
    fill_format.solid()
    _apply_color(fill_format.fore_color, color)
    if color.transparency:
        opaque = round((1.0 - color.transparency) * 100000)
        [value] = fill_format._xPr.find(qn("a:solidFill"))
        value.append(parse_xml(f'<a:alpha {nsdecls("a")} val="{opaque}"/>'))


_MIN_SLIDE_SIDE_IN = 1.0  # PowerPoint refuses a slide smaller than 1in on either side


class _Transform:
    """Maps pik inches (y-up) to slide inches (y-down), with a margin.

    PowerPoint requires each slide dimension to be at least 1in; a small
    diagram (or a very small margin) can fall under that on its own, so
    slide_width/slide_height are clamped up to it, and the extra space is
    split evenly as additional margin so the diagram stays centered
    rather than pinned in a corner.

    With `origin` (slide inches), the diagram's top left goes there
    instead, on a slide whose size is someone else's (a template's), and
    `margin` is unused.
    """

    def __init__(
        self,
        bbox: tuple[float, float, float, float],
        margin: float,
        origin: tuple[float, float] | None = None,
    ):
        self.x0, self.y0, self.x1, self.y1 = bbox
        natural_w = (self.x1 - self.x0) + 2 * margin
        natural_h = (self.y1 - self.y0) + 2 * margin
        self.slide_width = max(natural_w, _MIN_SLIDE_SIDE_IN)
        self.slide_height = max(natural_h, _MIN_SLIDE_SIDE_IN)
        self.margin_x = margin + (self.slide_width - natural_w) / 2
        self.margin_y = margin + (self.slide_height - natural_h) / 2
        if origin is not None:
            self.margin_x, self.margin_y = origin

    def rect(self, shape: Shape) -> tuple[float, float, float, float]:
        """Return (left, top, width, height) in inches for shape's own
        box: its bbox, or a turned shape's unturned (drawn_size()), which
        PowerPoint turns about the same center."""
        w, h = drawn_size(shape)
        left = (shape.cx - w / 2 - self.x0) + self.margin_x
        top = (self.y1 - (shape.cy + h / 2)) + self.margin_y
        return left, top, w, h

    def point(self, pt: tuple[float, float]) -> tuple[float, float]:
        return (pt[0] - self.x0) + self.margin_x, (self.y1 - pt[1]) + self.margin_y


# What each of layout.ARROWHEADS is in OOXML (ST_LineEndType), and each
# size (ST_LineEndWidth and ST_LineEndLength alike; medium is the default).
_LINE_END_TYPE = {"triangle": "triangle", "open": "arrow", "stealth": "stealth",
                  "diamond": "diamond", "oval": "oval", "none": "none"}
_LINE_END_SIZE = {"small": "sm", "large": "lg"}


def _set_arrowheads(line, shape: Shape) -> None:
    """python-pptx has no high-level arrowhead API; add the OOXML elements
    directly. <a:headEnd> is the line's start, <a:tailEnd> its end."""
    ln = line._get_or_add_ln()
    for tag, (kind, size) in zip(("a:headEnd", "a:tailEnd"), arrowheads(shape)):
        el = ln.find(qn(tag))
        if el is None:
            el = ln.makeelement(qn(tag), {})
            ln.append(el)
        el.set("type", _LINE_END_TYPE[kind])
        if size is not None:
            el.set("w", _LINE_END_SIZE[size])
            el.set("len", _LINE_END_SIZE[size])


def _no_theme_effects(pptx_shape) -> None:
    """Stop `pptx_shape` inheriting its theme's effects (a drop shadow,
    typically). python-pptx gives every autoshape, connector and freeform
    a `<p:style>` whose `effectRef` (idx 2 for a shape, 1 for a connector,
    checked) points into the theme's effect styles, and many real
    templates' "moderate" style there has an `outerShdw` -- so every shape
    came out shadowed under such a `--template`. An empty `<a:effectLst/>`
    in the shape's own `spPr`, which is what `shadow.inherit = False`
    writes, overrides the style's effects outright. Fill and line need no
    such treatment: pikslide always sets both explicitly."""
    pptx_shape.shadow.inherit = False


def _apply_line_style(line, shape: Shape) -> None:
    if shape.sw < 0:
        line.fill.background()
        return
    _apply_color(line.color, shape.color or Color(rgb=0))
    line.width = Pt(max(shape.sw, 0.001) * 72)
    if shape.dashed > 0:
        line.dash_style = MSO_LINE_DASH_STYLE.DASH
    elif shape.dotted > 0:
        line.dash_style = MSO_LINE_DASH_STYLE.ROUND_DOT


def _apply_run_font(run, flags: list[str], typeface: str, lang: str = DEFAULT_LANG) -> None:
    """Set a run's font family (docs/spec.md SS3.3): by default the
    theme's own minor font (`+mn-lt`/`+mn-ea`), or its major (heading)
    font (`+mj-lt`/`+mj-ea`) when the `major` string attribute is present --
    kept as a symbolic theme reference, exactly like a `theme` color
    (never resolved to a literal family here, checked: round-trips and
    renders correctly through real PowerPoint, picking each script's own
    family, not just the Latin one), unless `typeface` (empty by default,
    §3.3/§3.7) is a literal family, which then overrides both the Latin
    and East Asian slots.

    python-pptx's `Font.name` only ever touches `<a:latin>` -- `<a:ea>` has
    no public API at all (checked), so it's set directly on the run's `rPr`.

    A run with East Asian characters in it is marked with its language
    (`lang`, text_language(): Korean for Hangul, Japanese for kana, else
    `lang`, the `lang` variable's), as PowerPoint marks text typed in it.
    PowerPoint picks the theme's East Asian font by it (an empty `<a:ea>`
    defers to the font for the language's script, `Jpan`, `Hang`, `Hans`
    or `Hant`), as `fit` does (PilFontMetrics); with no language, it draws
    the text in its own default font instead. Call this after setting
    `run.text`."""
    major = "major" in flags
    if typeface:
        latin_val = ea_val = typeface
    else:
        latin_val = "+mj-lt" if major else "+mn-lt"
        ea_val = "+mj-ea" if major else "+mn-ea"
    run.font.name = latin_val
    rPr = run.font._rPr
    ea = rPr.find(qn("a:ea"))
    if ea is None:
        ea = OxmlElement("a:ea")
        rPr.find(qn("a:latin")).addnext(ea)  # <a:ea> must follow <a:latin> in schema order
    ea.set("typeface", ea_val)
    language = text_language(run.text, lang)
    if language:
        rPr.set("lang", language)
        rPr.set("altLang", "en-US")


def _apply_text(pptx_shape, shape: Shape) -> None:
    """Draws `shape.texts` at `shape.text_sizes`/`.typeface` -- captured
    when this object was created (docs/spec.md SS3.3, ext; `pik/layout.py`
    `_layout_object()`), not read from some document-wide default here,
    so a later `medium`/`typeface` override elsewhere can't retroactively
    change already-drawn text."""
    if not shape.texts:
        return
    tf = pptx_shape.text_frame
    # A `fit` shape's own box was already sized to hold this text with no
    # wrapping needed (docs/spec.md SS3.3, ext -- see Shape.fit); word-wrap
    # is for a fixed, author-chosen size instead, which this isn't.
    tf.word_wrap = not shape.fit
    if shape.vertical:
        # East Asian vertical text (issue #36): PowerPoint's 縦書き.
        tf._bodyPr.set("vert", "eaVert")
    tf.vertical_anchor = {"top": MSO_ANCHOR.TOP, "bottom": MSO_ANCHOR.BOTTOM}.get(shape.anchor, MSO_ANCHOR.MIDDLE)
    # The insets are `margin` at the sides and `vmargin` at the top and
    # bottom (docs/spec.md SS3.3), which _autosize_text() already added to
    # a `fit` box's size -- not PowerPoint's own defaults.
    tf.margin_left = tf.margin_right = Inches(shape.text_margin)
    top = bottom = shape.text_vmargin
    # above/below (Shape.text_dy): the text is still middle-anchored, but
    # in an area cut short on the far side, so its middle moves by text_dy.
    if shape.text_dy > 0:
        bottom += 2 * shape.text_dy
    elif shape.text_dy < 0:
        top += -2 * shape.text_dy
    tf.margin_top, tf.margin_bottom = Inches(top), Inches(bottom)
    # An explicit above/below split (Shape.text_split): open space between
    # the halves, before the first below-slotted string.
    first_below = None
    if shape.text_split > 0:
        slots = assign_text_slots(shape.texts)
        first_below = next(i for i, slot in enumerate(slots) if slot.startswith("below"))
    for i, (text, flags) in enumerate(shape.texts):
        para = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        if i == first_below:
            para.space_before = Inches(shape.text_split)
        para.alignment = _alignment(flags)
        para.line_spacing = 1.0  # see _LINE_PITCH
        _apply_mark(para, shape, i)
        _add_string_run(para, shape, i, text, flags)


def _apply_mark(para, shape: Shape, i: int) -> None:
    """Make `para` the item of a list `shape.texts[i]` is (issue #118): its
    mark, in its text's color, and its hanging indent, written as
    PowerPoint's own Bullets and Numbering are; or no item, with no
    indent, whatever a template's own text style says. Each a child of
    `a:pPr` that goes after the spacing."""
    pPr = para._p.get_or_add_pPr()
    mark = shape.text_marks[i] if i < len(shape.text_marks) else None
    if mark is None:
        pPr.set("marL", "0")
        pPr.set("indent", "0")
        pPr.append(parse_xml(f"<a:buNone {nsdecls('a')}/>"))
        return
    left, text = list_indents(shape)[i]
    pPr.set("marL", str(Inches(text)))
    pPr.set("indent", str(-Inches(text - left)))
    if mark.level > 1:
        pPr.set("lvl", str(mark.level - 1))
    if mark.kind == "bullet":
        family, char, percent = _BULLETS[mark.style]
        size = f'<a:buSzPct {nsdecls("a")} val="{percent * 1000}"/>'
        font = f'typeface="{family}" pitchFamily="2" charset="2"'
        what = f'<a:buChar {nsdecls("a")} char="{char}"/>'
    else:
        size = f"<a:buSzTx {nsdecls('a')}/>"
        font = f"typeface={quoteattr(shape.typeface or ('+mj-ea' if mark.style == 'circled' else '+mj-lt'))}"
        what = f'<a:buAutoNum {nsdecls("a")} type="{_NUMBERS[mark.style]}"/>'
    for xml in (f"<a:buClrTx {nsdecls('a')}/>", size, f"<a:buFont {nsdecls('a')} {font}/>", what):
        pPr.append(parse_xml(xml))


def _add_string_run(para, shape: Shape, i: int, text: str, flags: list[str]) -> None:
    """`shape.texts[i]`, `text` with `flags`, as the run of `para`: in its
    font, at its size, in its color, and a hyperlink if it has an `href`
    (issue #91)."""
    run = para.add_run()
    run.text = text
    _apply_run_font(run, flags, shape.typeface, shape.lang)
    run.font.bold = "bold" in flags
    run.font.italic = "italic" in flags
    run.font.size = _font_size(flags, shape.text_sizes)
    slides = _slide_count(run.part)
    _apply_color(run.font.color, string_color(shape, i, slides) or Color(rgb=0))
    target = string_link(shape, i, slides)
    if target is not None:
        hlink = _set_link(run.font._rPr, target, run.part)
        if hlink is not None and shape.text_colors[i] is not None:
            # PowerPoint draws a hyperlink in the theme's hyperlink color,
            # whatever the run's own, unless this extension says to keep
            # the run's (checked); a PowerPoint before 2019, in the theme's
            # still.
            hlink.append(parse_xml(_KEEP_RUN_COLOR))
    _end_paragraph(para, run)


def _end_paragraph(para, run) -> None:
    """Give `para` its end mark (`a:endParaRPr`) in the font of `run`, its
    last, as PowerPoint writes one on each paragraph, but linking nowhere:
    without it, a PDF that PowerPoint saves leaves out the hyperlinks of
    the paragraph's runs (checked)."""
    rPr = run.font._rPr
    end = para._p.get_or_add_endParaRPr()
    for name, value in rPr.attrib.items():
        end.set(name, value)
    for child in rPr:
        if child.tag != qn("a:hlinkClick"):
            end.append(copy.deepcopy(child))


#: PowerPoint's hyperlink-color extension (Office 2019 and later, not
#: ECMA-376's) on an `a:hlinkClick`: `val="tx"` draws the hyperlink in its
#: run's own color, still underlined, not the theme's hyperlink color
#: (checked: without it, a run's own fill is ignored).
_KEEP_RUN_COLOR = (
    f"<a:extLst {nsdecls('a')}>"
    '<a:ext uri="{A12FA001-AC4F-418D-AE19-62706E023703}">'
    '<ahyp:hlinkClr xmlns:ahyp="http://schemas.microsoft.com/office/drawing/2018/hyperlinkcolor" val="tx"/>'
    "</a:ext>"
    "</a:extLst>"
)


def _set_link(owner, target: str, part):
    """Make `owner`, a shape's `p:cNvPr` or a run's `a:rPr`, link to
    `target` (issue #91), with the relationship it needs from `part`, the
    slide's: a slide-show jump, a slide of the deck by its number, or else
    a URL or a file's path, as written (checked: PowerPoint reads a
    target with spaces or Japanese in it as it is). A slide the deck
    doesn't have links nowhere: the command's deck has one slide only,
    which build() warns of, and render_into() checks the deck first.
    Returns the `a:hlinkClick`, or None."""
    number = slide_number(target)
    if number is not None:
        slides = part.package.presentation_part.presentation.slides
        if number > len(slides):
            return None
    hlink = owner.get_or_add_hlinkClick()
    if target in SHOW_JUMPS:
        hlink.rId = ""
        hlink.action = f"ppaction://hlinkshowjump?jump={SHOW_JUMPS[target]}"
    elif number is not None:
        hlink.rId = part.relate_to(slides[number - 1].part, RT.SLIDE)
        hlink.action = "ppaction://hlinksldjump"
    else:
        hlink.rId = part.relate_to(target, RT.HYPERLINK, is_external=True)
    return hlink


def _slide_count(part) -> int:
    """How many slides the deck of `part`, a slide's, has."""
    return len(part.package.presentation_part.presentation.slides)


def _link_shape(pptx_shape, shape: Shape) -> None:
    """Make `pptx_shape`, drawn for `shape` (the shape itself, or a text box
    of its labels), a click target to its `link`, if it has one."""
    if shape.link is not None:
        _set_link(pptx_shape._element._nvXxPr.cNvPr, shape.link, pptx_shape.part)


def missing_slides(slide, shapes: list[Shape]) -> list[tuple[Shape, int]]:
    """Each link in `shapes` (LayoutResult.shapes) to a slide by its number
    that the deck `slide` is in doesn't have: the object it is written on
    (written_links()), and the number."""
    count = _slide_count(slide.part)
    return [(owner, number) for owner, target, _objects in written_links(shapes)
            if (number := slide_number(target)) is not None and number > count]


#: The OOXML SVG-picture extension (Microsoft's own, not ECMA-376): a
#: {GUID} extension on <a:blip> naming a *second* blip, the real SVG,
#: which a modern viewer shows in place of the <a:blip> it's attached to
#: (the PNG fallback older ones use) -- checked against real PowerPoint,
#: rendering the SVG (a crisp vector circle), not the fallback (a solid
#: rectangle) purposely made to look different, so this is really being
#: read, not just tolerated as unrecognized markup.
_SVG_EXT_URI = "{96DAC541-7B7A-43D3-8B79-37D633B846F1}"


def _attach_svg_extension(picture, svg_path: str) -> None:
    """Add `svg_path`'s own bytes to the package as an image part, and
    reference it from `picture`'s <a:blip> as the SVG extension (docs/
    spec.md SS3.5) -- `picture` itself was already added from a *rasterized
    PNG* (see _add_image_shape()), since python-pptx cannot add an SVG at
    all (add_picture() raises TypeError, checked: it reads the image with
    Pillow, which can't read SVG either). The SVG part is added the same
    way, bypassing python-pptx's Image/ImagePart helper (also Pillow-
    based) with a raw ImagePart instead -- content type "image/svg+xml"
    needs no image dimensions read from it at all, only its bytes."""
    with open(svg_path, "rb") as f:
        svg_bytes = f.read()
    package = picture.part.package
    svg_part = ImagePart(package.next_image_partname("svg"), "image/svg+xml", package, svg_bytes)
    svg_rId = picture.part.relate_to(svg_part, RT.IMAGE)
    ext_xml = (
        f"<a:extLst {nsdecls('a', 'r')}>"
        f'<a:ext uri="{_SVG_EXT_URI}">'
        f'<asvg:svgBlip xmlns:asvg="http://schemas.microsoft.com/office/drawing/2016/SVG/main" r:embed="{svg_rId}"/>'
        "</a:ext>"
        "</a:extLst>"
    )
    picture._element.blipFill.blip.append(parse_xml(ext_xml))


def _add_image_shape(container, shape: Shape, tf: _Transform, name: str):
    """`image` (docs/spec.md SS3.5). A Picture has no text_frame of its own
    in python-pptx (checked, like a connector), so any text on it is drawn
    as a separate textbox, centred over it -- one box, not per-string
    floating labels the way a line's text is (SS3.5: "a separate text box
    centred on it", singular).

    An SVG is embedded together with a PNG fallback for older viewers
    (see _attach_svg_extension()): add_picture() itself gets the
    rasterized PNG (rasterize_svg(), the same rsvg-convert path
    layout.py's own sizing already uses), then the real SVG is attached
    to it afterward."""
    assert shape.image_path is not None
    left, top, w, h = tf.rect(shape)
    w, h = max(w, 0.01), max(h, 0.01)
    if shape.image_path.lower().endswith(".svg"):
        png_bytes = rasterize_svg(shape.image_path)
        picture = container.shapes.add_picture(
            io.BytesIO(png_bytes), Inches(left), Inches(top), width=Inches(w), height=Inches(h)
        )
        _attach_svg_extension(picture, shape.image_path)
    else:
        picture = container.shapes.add_picture(shape.image_path, Inches(left), Inches(top), width=Inches(w), height=Inches(h))
    picture.name = name
    if shape.alt_text:
        # python-pptx 1.0.2 has no real `alt_text` property (checked: it
        # silently becomes a plain, never-saved instance attribute --
        # `pic.alt_text = "..."` raises nothing and even reads back
        # correctly in memory, but the saved file's `descr` is untouched).
        # The actual OOXML attribute is `p:cNvPr/@descr`; add_picture()
        # already sets it to the filename, so this overrides that default.
        picture._element.nvPicPr.cNvPr.set("descr", shape.alt_text)

    if not shape.texts:
        return picture
    textbox = container.shapes.add_textbox(Inches(left), Inches(top), Inches(w), Inches(h))
    text_frame = textbox.text_frame
    text_frame.word_wrap = not shape.fit
    text_frame.vertical_anchor = MSO_ANCHOR.MIDDLE
    text_frame.margin_left = text_frame.margin_right = 0
    text_frame.margin_top = text_frame.margin_bottom = 0
    for i, (text, flags) in enumerate(shape.texts):
        para = text_frame.paragraphs[0] if i == 0 else text_frame.add_paragraph()
        para.alignment = PP_ALIGN.CENTER
        para.line_spacing = 1.0  # see _LINE_PITCH
        _add_string_run(para, shape, i, text, flags)
    _link_shape(textbox, shape)
    return picture


def _add_block_shape(container, shape: Shape, tf: _Transform, name: str):
    left, top, w, h = tf.rect(shape)
    w, h = max(w, 0.01), max(h, 0.01)
    # A `shape`'s preset was validated in layout.py's _resolve_preset_name();
    # roundRect is *literally* MSO_SHAPE.ROUNDED_RECTANGLE (checked), so the
    # rad -> adjustments[0] branch just below applies to `shape roundRect`
    # exactly as it does to `box rad ...`.
    autoshape_type = MSO_SHAPE.from_xml(preset_of(shape) or "rect")
    pptx_shape = container.shapes.add_shape(autoshape_type, Inches(left), Inches(top), Inches(w), Inches(h))
    _no_theme_effects(pptx_shape)
    pptx_shape.name = name
    if autoshape_type == MSO_SHAPE.ROUNDED_RECTANGLE and shape.rad > 0:
        # `adjustments[0]` is the corner radius as a fraction of min(w, h),
        # not an absolute length. `rad == 0` (no explicit `rad` attribute,
        # for either `box rad ...` or a bare `shape roundRect`) leaves
        # python-pptx's own sensible default (checked: ~1/6) alone, rather
        # than flattening a plain `shape roundRect`'s corners to square.
        pptx_shape.adjustments[0] = min(0.5, shape.rad / min(w, h))
    if shape.adjust:
        _set_adjust_values(pptx_shape, shape)
    if shape.rotate:
        pptx_shape.rotation = shape.rotate
    for flip, flipped in (("flipH", shape.flip_h), ("flipV", shape.flip_v)):
        if flipped:
            pptx_shape._element.spPr.get_or_add_xfrm().set(flip, "1")

    if shape.kind == "text":
        pptx_shape.fill.background()
        pptx_shape.line.fill.background()
    else:
        if shape.fill is None:
            pptx_shape.fill.background()
        else:
            _apply_fill(pptx_shape.fill, shape.fill)
        _apply_line_style(pptx_shape.line, shape)

    _apply_text(pptx_shape, shape)
    return pptx_shape


def _set_adjust_values(pptx_shape, shape: Shape) -> None:
    """Write a preset's adjust values (Shape.adjust, issue #20) into its
    `<a:avLst>` by name, over any already there (`rad`'s), and every
    other one at its default: PowerPoint can't open a deck whose `avLst`
    has only some of a preset's values (checked, issue #27)."""
    geometry = pptx_shape._element.spPr.prstGeom
    values = dict(ADJUST_VALUES.get(shape.preset or "", ()))
    values.update((gd.name, int(gd.fmla.split()[1])) for gd in geometry.gd_lst)
    values.update((name, round(value)) for name, value in shape.adjust.items())
    geometry.rewrite_guides(list(values.items()))


def _add_line_shape(container, shape: Shape, tf: _Transform, name: str):
    assert shape.path is not None
    points = [tf.point(p) for p in shape.path]

    if shape.routed:
        connector = _add_elbow_connector(container, points, curved=shape.connector_path == "curved")
        _no_theme_effects(connector)
        connector.name = name
        _apply_line_style(connector.line, shape)
        _set_arrowheads(connector.line, shape)
        drawn = connector
    elif len(points) == 2 and shape.kind != "arc":
        (x1, y1), (x2, y2) = points
        connector = container.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, Inches(x1), Inches(y1), Inches(x2), Inches(y2))
        _no_theme_effects(connector)
        connector.name = name
        _apply_line_style(connector.line, shape)
        _set_arrowheads(connector.line, shape)
        drawn = connector
    else:
        if shape.kind == "arc":
            freeform = _add_curve_freeform(container, shape, tf, [_arc_curve(shape)])
        elif shape.kind == "spline":
            freeform = _add_curve_freeform(container, shape, tf, spline_curves(shape.path))
        else:
            x0, y0 = points[0]
            builder = container.shapes.build_freeform(Inches(x0), Inches(y0))
            builder.add_line_segments([(Inches(x), Inches(y)) for x, y in points[1:]], close=shape.closed)
            freeform = builder.convert_to_shape()
        _no_theme_effects(freeform)
        freeform.name = name
        if shape.closed and shape.fill is not None:
            # Filled as any closed shape is (issue #53): an open line, never.
            _apply_fill(freeform.fill, shape.fill)
        else:
            freeform.fill.background()
        _apply_line_style(freeform.line, shape)
        _set_arrowheads(freeform.line, shape)
        drawn = freeform

    _add_line_text(container, shape, tf, name)
    return drawn


# PowerPoint's own least extent for a connector, in EMU (1pt): an elbow's
# adjust values are fractions of its extent, so it can't be 0 where one
# is measured along it. An end moves by half of what it adds, at most.
_MIN_CONNECTOR_EXTENT = 12700


def _add_elbow_connector(container, points: list[tuple[float, float]], curved: bool = False):
    """An elbow connector through `points` (slide inches, y down; each
    segment horizontal or vertical, at most five), or with `curved` a
    curved connector drawn along them: python-pptx's elbow connector, its
    geometry rewritten as PowerPoint writes one. Each preset
    bentConnector2..5 starts out horizontally from its box's top left and
    ends at its bottom right, bending once to four times; a straight one is
    a bentConnector3 of no height. A route that starts out vertically is
    the same turned a quarter. Flips point it the right way, and the
    adjust values put its bends where the route's are. curvedConnector2..5
    take the same, and curve through the bends (layout's
    curved_connector())."""
    pts = [(Emu(Inches(x)), Emu(Inches(y))) for x, y in points]
    n = len(pts) - 1
    (sx, sy), (ex, ey) = pts[0], pts[-1]
    dx, dy = ex - sx, ey - sy
    if n == 1 or abs(pts[1][1] - sy) <= abs(pts[1][0] - sx):
        # Starts out horizontally: local x and y are the slide's, flipped.
        rot, fx, fy, w, h = 0, -1 if dx < 0 else 1, -1 if dy < 0 else 1, abs(dx), abs(dy)
        if n == 1 and dx == 0:
            # Vertical and straight: turned a quarter, local x runs down.
            rot, fx, fy, w, h = 5400000, -1 if dy < 0 else 1, 1, abs(dy), 0
    else:
        # Turned a quarter clockwise: local x runs down the slide, local y left.
        rot, fx, fy, w, h = 5400000, -1 if dy < 0 else 1, 1 if dx <= 0 else -1, abs(dy), abs(dx)

    def local(p: tuple[int, int]) -> tuple[float, float]:
        px, py = p[0] - sx, p[1] - sy
        return (fx * px, fy * py) if rot == 0 else (fx * py, -fy * px)

    # Grow a dimension an adjust value is measured along to the least
    # extent, about the middle, so the bends stay where they are.
    w2 = max(w, _MIN_CONNECTOR_EXTENT) if n >= 3 else w
    h2 = max(h, _MIN_CONNECTOR_EXTENT) if n >= 4 else h
    shift = ((w2 - w) / 2, (h2 - h) / 2)
    xs = [local(p)[0] + shift[0] for p in pts]
    ys = [local(p)[1] + shift[1] for p in pts]
    values = [xs[1] / w2, ys[2] / h2, xs[3] / w2][: n - 2] if n >= 3 else []

    connector = container.shapes.add_connector(MSO_CONNECTOR.ELBOW, sx, sy, ex, ey)
    sp_pr = connector._element.spPr
    xfrm = sp_pr.find(qn("a:xfrm"))
    for name in ("rot", "flipH", "flipV"):
        xfrm.attrib.pop(name, None)
    if rot:
        xfrm.set("rot", str(rot))
    if fx < 0:
        xfrm.set("flipH", "1")
    if fy < 0:
        xfrm.set("flipV", "1")
    cx, cy = (sx + ex) / 2, (sy + ey) / 2
    xfrm.find(qn("a:off")).set("x", str(round(cx - w2 / 2)))
    xfrm.find(qn("a:off")).set("y", str(round(cy - h2 / 2)))
    xfrm.find(qn("a:ext")).set("cx", str(round(w2)))
    xfrm.find(qn("a:ext")).set("cy", str(round(h2)))
    geometry = sp_pr.find(qn("a:prstGeom"))
    geometry.set("prst", f"{'curved' if curved else 'bent'}Connector{3 if n == 1 else n}")
    av_lst = geometry.find(qn("a:avLst"))
    if av_lst is None:
        av_lst = OxmlElement("a:avLst")
        geometry.insert(0, av_lst)
    for gd in list(av_lst):
        av_lst.remove(gd)
    for i, value in enumerate(values, start=1):
        gd = OxmlElement("a:gd")
        gd.set("name", f"adj{i}")
        gd.set("fmla", f"val {round(value * 100000)}")
        av_lst.append(gd)
    return connector


def _arc_curve(shape: Shape) -> tuple[tuple[float, float], ...]:
    """An arc's curve, pikchr's quadratic Bezier (arc_control_point()), as
    the cubic one (start, control, control, end) PowerPoint's own Curve
    tool writes: the same curve, its two control points two thirds of the
    way from each end to the quadratic's."""
    assert shape.path is not None
    start, end = shape.path
    qx, qy = arc_control_point(start, end, shape.cw)
    c1 = (start[0] + 2 / 3 * (qx - start[0]), start[1] + 2 / 3 * (qy - start[1]))
    c2 = (end[0] + 2 / 3 * (qx - end[0]), end[1] + 2 / 3 * (qy - end[1]))
    return (start, c1, c2, end)


def _add_curve_freeform(container, shape: Shape, tf: _Transform, curves: list[tuple[tuple[float, float], ...]]):
    """A line drawn as `curves`, cubic Beziers end to end, as a freeform
    whose path is those curves (`a:cubicBezTo`), closed if the line is:
    an arc's one curve (_arc_curve()), or a spline's through each of its
    points (spline_curves()). So it stays a curve for a person editing
    the slide, each point one they can move (Edit Points), and PowerPoint
    points its arrowheads along it. python-pptx's freeform builder draws
    only straight segments, so it builds the shape on the box round the
    curve, and the path is rewritten. The control points can lie outside
    that box: PowerPoint draws a path beyond its frame."""
    xs, ys = zip(*(tf.point(p) for p in line_points(shape)))
    left, top = Inches(min(xs)), Inches(min(ys))
    builder = container.shapes.build_freeform(left, top)
    builder.add_line_segments([(Inches(max(xs)), Inches(max(ys)))], close=False)
    freeform = builder.convert_to_shape()

    def command(tag: str, *points: tuple[float, float]):
        el = OxmlElement(tag)
        for p in points:
            x, y = tf.point(p)
            pt = OxmlElement("a:pt")
            pt.set("x", str(Inches(x) - left))
            pt.set("y", str(Inches(y) - top))
            el.append(pt)
        return el

    path = freeform._element.spPr.find(qn("a:custGeom")).find(qn("a:pathLst"))[0]
    for el in list(path):
        path.remove(el)
    path.append(command("a:moveTo", curves[0][0]))
    for _start, c1, c2, end in curves:
        path.append(command("a:cubicBezTo", c1, c2, end))
    if shape.closed:
        path.append(OxmlElement("a:close"))
    return freeform


def _alignment(flags: list[str]) -> PP_ALIGN:
    """A string's paragraph alignment: ljust/rjust line an object's
    strings up on their left/right edges, otherwise they're centered."""
    return PP_ALIGN.LEFT if "ljust" in flags else PP_ALIGN.RIGHT if "rjust" in flags else PP_ALIGN.CENTER


def _line_label_rects(shape: Shape) -> list[tuple[tuple[float, float, float, float], str, list[str]]]:
    """Compute each text label's (x0, y0, x1, y1) rect in pik space (y-up,
    unmargined), alongside its text/flags -- shared by _add_line_text()
    (which draws these) and _content_bbox() (which needs to know how far
    they extend beyond shape.bbox, since a line's own bbox -- just its
    path -- doesn't account for labels floating above/below it). Sized at
    `shape.text_sizes` -- this line's own, as it stood when written
    (docs/spec.md SS3.3, ext) -- not some other, possibly later, size."""
    if not shape.texts:
        return []
    base_size_pt = shape.text_sizes.get("medium", 10.5 / 72.0) * 72.0
    label_box_h = base_size_pt * _LINE_PITCH / 72.0  # one line, as PowerPoint sets it
    label_step = base_size_pt / 9.0 * _LABEL_STEP_IN
    bx0, by0, bx1, by1 = shape.bbox
    cx = (bx0 + bx1) / 2
    cy = (by0 + by1) / 2
    # Every label gets the same width (Shape.label_width), so that aligning
    # each within its box (_alignment()) lines the labels up with each
    # other: ljust ones on a shared left edge, rjust ones on a shared
    # right edge.
    box_w = max(shape.label_width, 0.3)
    # ljust/rjust (docs/spec.md SS3.1): the labels start at the line's left
    # end (end at its right end) instead, `margin` in from it, as a
    # string sits `margin` in from a box's side.
    if shape.aligned:
        return _aligned_label_rects(shape, box_w, label_box_h, label_step)
    if shape.just == "ljust":
        lx0 = bx0 + shape.text_margin
    elif shape.just == "rjust":
        lx0 = bx1 - shape.text_margin - box_w
    else:
        lx0 = cx - box_w / 2
    out = []
    for (text, flags), slot in zip(shape.texts, assign_text_slots(shape.texts)):
        dy = slot_step(slot) * label_step
        y = cy + dy
        out.append(((lx0, y - label_box_h / 2, lx0 + box_w, y + label_box_h / 2), text, flags))
    return out


def _aligned_label_rects(shape: Shape, box_w: float, box_h: float,
                         step: float) -> list[tuple[tuple[float, float, float, float], str, list[str]]]:
    """An `aligned` line's labels (issue #54), each its box unturned,
    centered where the box goes: placed as a level line's are, but along
    the line and across it, read in its direction (label_angle()). Each is
    drawn turned by that angle about its center."""
    assert shape.path is not None
    (x0, y0), (x1, y1) = shape.path[0], shape.path[-1]
    angle = math.radians(label_angle(shape))
    ux, uy = math.cos(angle), math.sin(angle)
    vx, vy = -uy, ux
    length = math.dist((x0, y0), (x1, y1))
    if shape.just == "ljust":
        along = -length / 2 + shape.text_margin + box_w / 2
    elif shape.just == "rjust":
        along = length / 2 - shape.text_margin - box_w / 2
    else:
        along = 0.0
    mx, my = (x0 + x1) / 2, (y0 + y1) / 2
    out = []
    for (text, flags), slot in zip(shape.texts, assign_text_slots(shape.texts)):
        across = slot_step(slot) * step
        cx, cy = mx + along * ux + across * vx, my + along * uy + across * vy
        out.append(((cx - box_w / 2, cy - box_h / 2, cx + box_w / 2, cy + box_h / 2), text, flags))
    return out


def _label_corners(shape: Shape, box: tuple[float, float, float, float],
                   rect: tuple[float, float, float, float] | None = None) -> list[tuple[float, float]]:
    """The corners of `rect` (default: the label's `box` itself), in a
    line's label box `box`, as drawn: turned about the box's center by an
    `aligned` line's label_angle()."""
    x0, y0, x1, y1 = rect or box
    center = ((box[0] + box[2]) / 2, (box[1] + box[3]) / 2)
    return turn_about(center, label_angle(shape), [(x0, y0), (x1, y0), (x1, y1), (x0, y1)])


def _bounds(points: list[tuple[float, float]]) -> tuple[float, float, float, float]:
    xs, ys = [x for x, _y in points], [y for _x, y in points]
    return min(xs), min(ys), max(xs), max(ys)


def _text_outlines(shape: Shape, metrics: PilFontMetrics) -> list[list[tuple[float, float]]]:
    """Each of `shape.texts` as drawn: its rectangle (_text_rects()), as
    four corners, turned with a turned shape (turn()), or about its own
    label box's center on an `aligned` line (_label_corners())."""
    rects = _text_rects(shape, metrics)
    if shape.kind in LINE_LIKE and label_angle(shape):
        return [_label_corners(shape, box, rect) for rect, (box, _t, _f) in zip(rects, _line_label_rects(shape))]
    return [turn(shape, [(x0, y0), (x1, y0), (x1, y1), (x0, y1)]) for x0, y0, x1, y1 in rects]


def _text_rects(shape: Shape, metrics: PilFontMetrics) -> list[tuple[float, float, float, float]]:
    """Where each of `shape.texts` is drawn, as (x0, y0, x1, y1) in pik
    space (y up), one rectangle per string, as wide as the string itself:
    a line's labels in their boxes (_line_label_rects()), an image's text
    centred on it, and any other object's in its text frame, anchored
    and inset as _apply_text() sets it. Text that wraps is taken
    as one line the width of its frame, but with `wrap` as its lines. A
    list's item is taken with its mark."""
    if not shape.texts:
        return []
    if shape.vertical:
        # Columns, the first on the right, centered as a whole across the
        # object; each as long as its text, set in the text area's height.
        widths = [metrics.line_height(flags, shape.text_sizes) for _text, flags in shape.texts]
        own_w, own_h = drawn_size(shape)
        usable = None if shape.fit or shape.kind not in _FRAMED_TEXT_KINDS else _text_area_height(shape)
        right = shape.cx + sum(widths) / 2
        out = []
        for (text, flags), w in zip(shape.texts, widths):
            length = metrics.column_length(text, flags, shape.text_sizes, shape.typeface, shape.lang)
            if usable is not None:
                length = min(length, usable)
            if "ljust" in flags:
                top = shape.cy + own_h / 2 - shape.text_vmargin
            elif "rjust" in flags:
                top = shape.cy - own_h / 2 + shape.text_vmargin + length
            else:
                top = shape.cy + length / 2
            out.append((right - w, top - length, right, top))
            right -= w
        return out
    if shape.kind in LINE_LIKE:
        out = []
        for (x0, y0, x1, y1), text, flags in _line_label_rects(shape):
            w = metrics.text_width(text, flags, shape.text_sizes, shape.typeface, shape.lang)
            left = x0 if "ljust" in flags else x1 - w if "rjust" in flags else (x0 + x1 - w) / 2
            out.append((left, y0, left + w, y1))
        return out
    image = shape.kind == "image"
    margin = 0.0 if image else shape.text_margin
    own_w, _own_h = drawn_size(shape)
    usable = None
    if not shape.fit:
        usable = own_w if image else _text_area_width(shape) if shape.kind in _FRAMED_TEXT_KINDS else None
    heights = [metrics.line_height(flags, shape.text_sizes) for _text, flags in shape.texts]
    widths = [metrics.text_width(text, flags, shape.text_sizes, shape.typeface, shape.lang)
              for text, flags in shape.texts]
    indents = string_indents(metrics, shape)
    lines = wrapped_widths(metrics, shape, _text_area_width(shape)) if shape.wrap else None
    if lines is None:
        lines = [[w] for w in widths]
    heights = [h * len(line) for h, line in zip(heights, lines)]
    widths = [max(indent.first + line[0], *(indent.rest + w for w in line[1:])) - indent.left if line[1:]
              else indent.first + line[0] - indent.left for indent, line in zip(indents, lines)]
    split = 0.0 if image else shape.text_split
    first_below = None
    if split > 0:
        slots = assign_text_slots(shape.texts)
        first_below = next(i for i, slot in enumerate(slots) if slot.startswith("below"))
    if shape.anchor is not None:
        top = anchored_top(shape, sum(heights))
    else:
        top = shape.cy + (0.0 if image else shape.text_dy) + (sum(heights) + split) / 2
    out = []
    for i, ((_text, flags), w, h, indent) in enumerate(zip(shape.texts, widths, heights, indents)):
        if i == first_below:
            top -= split
        if usable is not None:
            w = min(w, usable - indent.left)
        if "ljust" in flags and not image:
            left = shape.cx - own_w / 2 + margin + indent.left
        elif "rjust" in flags and not image:
            left = shape.cx + own_w / 2 - margin - w
        else:
            left = shape.cx - w / 2 + indent.left / 2
        out.append((left, top - h, left + w, top))
        top -= h
    return out


def _add_line_text(container, shape: Shape, tf: _Transform, name: str) -> None:
    """A connector/freeform shape has no text_frame in python-pptx, so a
    line's text (e.g. an arrow's label) is rendered as small floating
    textboxes instead, placed above/on/below the line per
    assign_text_slots(); named "<line name> text <k>" (docs/spec.md SS3.1,
    ext), 1-based among *this line's own* labels, not a diagram-wide count,
    after `name`, the one the line itself has on the slide."""
    for i, ((x0, y0, x1, y1), text, flags) in enumerate(_line_label_rects(shape), start=1):
        left, top = tf.point((x0, y1))
        textbox = container.shapes.add_textbox(Inches(left), Inches(top), Inches(x1 - x0), Inches(y1 - y0))
        textbox.name = _label_name(name, i)
        text_frame = textbox.text_frame
        text_frame.word_wrap = False
        text_frame.margin_left = text_frame.margin_right = 0
        text_frame.margin_top = text_frame.margin_bottom = 0
        para = text_frame.paragraphs[0]
        para.alignment = _alignment(flags)
        para.line_spacing = 1.0  # see _LINE_PITCH
        _add_string_run(para, shape, i - 1, text, flags)
        _link_shape(textbox, shape)
        angle = label_angle(shape)
        if angle:
            textbox.rotation = -angle  # clockwise, about the box's center


def _label_name(name: str, k: int) -> str:
    """The name of the text box a line named `name` draws its `k`th label
    in (1-based)."""
    return f"{name} text {k}"


def _drawn_extent(shape: Shape) -> tuple[float, float, float, float]:
    """shape.bbox, expanded to also cover what is drawn outside it: a
    line's labels -- a line's own bbox is just its path, so a label
    floating above/below it (see _line_label_rects()) can stick out past
    it -- and a callout's tip or leader line (callout_points())."""
    x0, y0, x1, y1 = shape.bbox
    rects = [_bounds(_label_corners(shape, rect)) for rect, _t, _f in _line_label_rects(shape)] \
        if shape.kind in LINE_LIKE else []
    rects += [(x, y, x, y) for x, y in callout_points(shape)]
    for rx0, ry0, rx1, ry1 in rects:
        x0, y0, x1, y1 = min(x0, rx0), min(y0, ry0), max(x1, rx1), max(y1, ry1)
    return x0, y0, x1, y1


def object_list(shapes: list[Shape]) -> list[dict]:
    """Where each of `shapes` (flatten_shapes()) went, as --check's JSON
    gives it (docs/spec.md SS5): all of what is drawn, so the box round
    them is _content_bbox()'s (issue #21)."""
    return [_geometry(shape) for shape in shapes]


def _geometry(shape: Shape) -> dict:
    """Where `shape` went, as the source itself would measure it: x, y,
    wid and ht as `A.x`, `A.y`, `A.wid` and `A.ht` give them (inches, y
    up), and a callout's tip, which is often outside them (issue #30), and
    its leader line, whose bends can be too, and a preset shape's rotate,
    flipH and flipV (issue #26); or for a line the points it passes
    through, and its labels' boxes, which can stick out past it. Where it
    links to, and where each of its strings does, if anywhere (issue
    #91)."""
    kind = f"shape {shape.preset}" if shape.kind == "shape" else shape.kind
    obj: dict = {"name": shape.name, "kind": kind}
    if shape.texts:
        obj["text"] = [text for text, _flags in shape.texts]
        if any(target is not None for target in shape.text_links):
            obj["href"] = [string_link(shape, i) for i in range(len(shape.texts))]
    if shape.link is not None:
        obj["link"] = shape.link
    if shape.path is not None:
        obj["points"] = [[round(x, 2), round(y, 2)] for x, y in shape.path]
        angle = label_angle(shape)
        labels = [_box(*_bounds(_label_corners(shape, rect))) for rect, _text, _flags in _line_label_rects(shape)]
        if angle:
            labels = [{**label, "angle": round(angle, 2)} for label in labels]
        if labels:
            obj["labels"] = labels
        attached = {which: end[0].name for which, end in zip(("start", "end"), shape.attached) if end is not None}
        if attached:
            obj["attached"] = attached
    else:
        obj.update(x=round(shape.cx, 2), y=round(shape.cy, 2), wid=round(shape.w, 2), ht=round(shape.h, 2))
        points = callout_points(shape)
        if points:
            obj["tip"] = [round(points[-1][0], 2), round(points[-1][1], 2)]
        if len(points) > 1:
            obj["leader"] = [[round(x, 2), round(y, 2)] for x, y in points]
        if shape.rotate:
            obj["rotate"] = round(shape.rotate, 2)
        obj.update({flip: True for flip, flipped in (("flipH", shape.flip_h), ("flipV", shape.flip_v)) if flipped})
    return obj


def _box(x0: float, y0: float, x1: float, y1: float) -> dict:
    return {"x": round((x0 + x1) / 2, 2), "y": round((y0 + y1) / 2, 2), "wid": round(x1 - x0, 2), "ht": round(y1 - y0, 2)}


def _content_bbox(result: LayoutResult) -> tuple[float, float, float, float]:
    """result.bbox, expanded to also cover what each shape draws outside
    its own (_drawn_extent()). flatten_shapes(), not result.shapes
    directly, since a line can be nested inside a block (docs/spec.md
    SS3.1, ext) at any depth."""
    x0, y0, x1, y1 = result.bbox
    for shape in flatten_shapes(result.shapes):
        sx0, sy0, sx1, sy1 = _drawn_extent(shape)
        x0, y0, x1, y1 = min(x0, sx0), min(y0, sy0), max(x1, sx1), max(y1, sy1)
    return x0, y0, x1, y1


# ---------------------------------------------------------------------------
# Template settings files (docs/spec.md SS3.8)
# ---------------------------------------------------------------------------


def find_settings_file(target_path: str, explicit: str | None = None) -> str | None:
    """A template's settings file (docs/spec.md SS3.8): `explicit`
    (`--settings FILE`) if given -- an error if it doesn't exist, and
    nothing is then looked for beside `target_path` -- else
    `<name>.theme.pik` beside `target_path` (whatever `--template` names),
    or `None` if there isn't one. The path rules of SS3.6 (`include`'s
    containment) do not apply, since this is the tool finding its own
    file, or the caller naming one directly, never a `.pik` naming one
    itself."""
    if explicit is not None:
        if not os.path.isfile(explicit):
            raise LayoutError(f"--settings file not found: {explicit}")
        return explicit
    stem, dot, _ext = target_path.rpartition(".")
    candidate = f"{stem}.theme.pik" if dot else f"{target_path}.theme.pik"
    return candidate if os.path.isfile(candidate) else None


# The space write_pptx() leaves round the diagram on a slide of its own.
_SLIDE_MARGIN = 0.15


def write_pptx(
    result: LayoutResult,
    path: str,
    margin: float = _SLIDE_MARGIN,
) -> None:
    """Render `result` (from :func:`pikslide.pik.layout.resolve_layout`, or
    `resolve_for_pptx`) to a single-slide PowerPoint file at `path`, sized
    to fit the diagram. Each shape draws with its *own* captured text
    size/family (docs/spec.md SS3.3, ext -- `Shape.text_sizes`/`.typeface`,
    as they stood when that object was written), not a single
    document-wide default; empty `typeface`, by far the common case, means
    a symbolic theme font reference rather than a literal name (see
    `_apply_run_font`), so a fresh standalone deck's own built-in Office
    theme decides the actual family, the same as any other new PowerPoint
    file.

    `margin` only needs to cover the diagram's own edge (e.g. a thick
    stroke's outer half, or PowerPoint's arrowhead overshoot) -- line
    labels are already accounted for by _content_bbox(), not by margin."""
    tf = _Transform(_content_bbox(result), margin)
    prs = Presentation()
    prs.slide_width = Emu(int(tf.slide_width * EMU_PER_INCH))
    prs.slide_height = Emu(int(tf.slide_height * EMU_PER_INCH))
    slide = prs.slides.add_slide(prs.slide_layouts[6])  # blank layout

    _add_all_shapes(slide, result.shapes, tf)
    prs.save(path)


# ---------------------------------------------------------------------------
# --template (docs/spec.md SS3.3 rule 1, SS4): a new standalone deck
# starting from another file's theme, instead of the built-in Office one.
# ---------------------------------------------------------------------------


def _normalize_potx(path: str) -> str:
    """python-pptx refuses to open a `.potx` as-is (`ValueError`, checked)
    -- the only actual difference from a `.pptx` is the content type
    declared for `/ppt/presentation.xml` (checked: `...template.main+xml`
    vs. `...presentation.main+xml`, nothing else). Rewrites just that and
    saves the result to a new temp file, whose path the caller is
    responsible for removing (`_open_template_base` does)."""
    with zipfile.ZipFile(path) as zin:
        content_types = zin.read("[Content_Types].xml").decode("utf-8")
    new_content_types = content_types.replace(
        "presentationml.template.main+xml", "presentationml.presentation.main+xml"
    )
    if new_content_types == content_types:
        raise LayoutError(f"{path}: doesn't look like a .potx (no template content type found)")
    fd, tmp_path = tempfile.mkstemp(suffix=".pptx")
    os.close(fd)
    with zipfile.ZipFile(path) as zin, zipfile.ZipFile(tmp_path, "w", zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            data = zin.read(item.filename)
            if item.filename == "[Content_Types].xml":
                data = new_content_types.encode("utf-8")
            zout.writestr(item, data)
    return tmp_path


def _open_template_base(path: str) -> tuple[Presentation, str | None]:
    """Open `path` (`.pptx` or `.potx`) as a base for a new standalone
    deck: every existing slide removed (docs/spec.md SS3.3: "stripped of
    its sample slides" -- generalized here to any `--template`, not just
    a bare `.potx`, since `--template` may just as well name a real,
    populated deck, and standalone output is one new slide, not the
    template's own N plus one). Returns the temp file path to remove
    afterward too, for a normalized `.potx` (`None` for a plain `.pptx`,
    opened directly, nothing to clean up)."""
    if not os.path.isfile(path):
        raise LayoutError(f"--template file not found: {path}")
    tmp_path = _normalize_potx(path) if path.lower().endswith(".potx") else None
    prs = Presentation(tmp_path if tmp_path is not None else path)
    sldIdLst = prs.slides._sldIdLst
    for sldId in list(sldIdLst):
        prs.part.drop_rel(sldId.get(qn("r:id")))
        sldIdLst.remove(sldId)
    return prs, tmp_path


def _template_layouts(prs: Presentation) -> list[tuple[int, str, object]]:
    """Every slide layout in `prs`, master by master, as (its master's
    number, from 1; its id; the layout). The id is the master's
    `sldLayoutId` for it: unique in the file, unlike a name, though
    PowerPoint doesn't show it."""
    return [
        (n, entry.get("id"), master.part.related_slide_layout(entry.rId))
        for n, master in enumerate(prs.slide_masters, start=1)
        for entry in master._element.sldLayoutIdLst
    ]


def _describe_layouts(layouts: list[tuple[int, str, object]]) -> str:
    return ", ".join(f"{layout.name!r} (id {layout_id}, master {n})" for n, layout_id, layout in layouts)


def _resolve_template_layout(prs: Presentation, layout_name: str):
    """The slide layout a new slide is made from (docs/spec.md SS3.8
    `layout`), which also fixes the master and so the theme (SS3.3):
    named, by its name or, all digits, its id (_template_layouts()), in
    any master -- a name two layouts share is an error that lists them,
    so that one can be named by its id; empty, the first layout, master by
    master, with exactly one content placeholder (_content_placeholder()):
    a Title and Content layout, which most templates have, found by its
    placeholders since a template's layouts often have no `type`. With no
    such layout, the first `blank`-type layout of the first master, or
    that master's own first layout."""
    all_layouts = _template_layouts(prs)
    if not all_layouts:
        raise LayoutError("this template has no slide masters/layouts at all")
    if not layout_name:
        for _n, _id, layout in all_layouts:
            if _content_placeholder(layout) is not None:
                return layout
        first_master = prs.slide_masters[0]
        for layout in first_master.slide_layouts:
            if layout.element.get("type") == "blank":
                return layout
        return first_master.slide_layouts[0]
    if layout_name.isdigit():
        for _n, layout_id, layout in all_layouts:
            if layout_id == layout_name:
                return layout
    named = [entry for entry in all_layouts if entry[2].name == layout_name]
    if len(named) > 1:
        raise LayoutError(
            f"{len(named)} slide layouts in this template are named {layout_name!r}: {_describe_layouts(named)}; "
            "name one by its id instead"
        )
    if named:
        return named[0][2]
    raise LayoutError(
        f"no slide layout named {layout_name!r} in this template; it has: {_describe_layouts(all_layouts)}"
    )


# A layout's title, date, footer and slide number placeholders; any other
# holds content. A subtitle counts as title, so a title slide has none.
_FOOTER_PLACEHOLDER_TYPES = {PP_PLACEHOLDER.DATE, PP_PLACEHOLDER.FOOTER, PP_PLACEHOLDER.SLIDE_NUMBER}
_NON_CONTENT_PLACEHOLDER_TYPES = {
    PP_PLACEHOLDER.TITLE, PP_PLACEHOLDER.CENTER_TITLE, PP_PLACEHOLDER.VERTICAL_TITLE, PP_PLACEHOLDER.SUBTITLE,
    *_FOOTER_PLACEHOLDER_TYPES,
}


def _is_content(placeholder) -> bool:
    return placeholder.placeholder_format.type not in _NON_CONTENT_PLACEHOLDER_TYPES


def _content_placeholder(layout):
    """`layout`'s content placeholder, if it has exactly one, as a Title
    and Content layout does; else None."""
    found = [p for p in layout.placeholders if _is_content(p)]
    return found[0] if len(found) == 1 else None


def _placeholder_rect(placeholder) -> tuple[float, float, float, float] | None:
    values = (placeholder.left, placeholder.top, placeholder.width, placeholder.height)
    if any(v is None for v in values):
        return None
    return tuple(Emu(v).inches for v in values)


def _content_area(prs: Presentation, layout) -> tuple[tuple[float, float, float, float], str]:
    """Where on a slide made from `layout` the diagram goes (docs/spec.md
    SS3.8): (left, top, width, height) in inches, and what the area is,
    for a message. It is the layout's content placeholder, if it has
    exactly one (_content_placeholder()); else its master's body
    placeholder, where the template sets text when a layout says nothing
    else, and which spans a two-column layout's both columns; else the
    area below the layout's title, as wide as it, down to its date, footer
    and slide number, or to the bottom of the slide: a Title Only layout's,
    in a template whose master has no body placeholder (issue #29); else
    the whole slide."""
    placeholder = _content_placeholder(layout)
    if placeholder is not None:
        rect = _placeholder_rect(placeholder)
        if rect is not None:
            return rect, f"the {placeholder.name!r} placeholder of layout {layout.name!r}"
    for placeholder in layout.slide_master.placeholders:
        if placeholder.placeholder_format.type == PP_PLACEHOLDER.BODY:
            rect = _placeholder_rect(placeholder)
            if rect is not None:
                return rect, f"the {placeholder.name!r} placeholder of the slide master"
    for placeholder in layout.placeholders:
        rect = _placeholder_rect(placeholder) if placeholder.placeholder_format.type == PP_PLACEHOLDER.TITLE else None
        if rect is not None:
            left, top, width, height = rect
            top += height
            footers = [_placeholder_rect(p) for p in layout.placeholders
                       if p.placeholder_format.type in _FOOTER_PLACEHOLDER_TYPES]
            bottom = min((r[1] for r in footers if r is not None and r[1] >= top), default=Emu(prs.slide_height).inches)
            if bottom > top:
                what = f"the area below the {placeholder.name!r} placeholder of layout {layout.name!r}"
                return (left, top, width, bottom - top), what
    return (0.0, 0.0, Emu(prs.slide_width).inches, Emu(prs.slide_height).inches), "the slide"


def _content_area_overflow(prs: Presentation, layout, result: LayoutResult) -> list[LayoutWarning]:
    """A warning, if the diagram is wider or taller than the content area
    it goes in: it is never scaled to fit (docs/spec.md SS4), so it runs
    past it, to the right and down. It names the objects that do, a
    line's labels and a callout's tip counting as part of it."""
    (_left, _top, area_w, area_h), what = _content_area(prs, layout)
    x0, y0, x1, y1 = _content_bbox(result)
    w, h = x1 - x0, y1 - y0
    if w <= area_w + 1e-6 and h <= area_h + 1e-6:
        return []
    past = []
    for shape in flatten_shapes(result.shapes):
        _sx0, sy0, sx1, _sy1 = _drawn_extent(shape)
        if sx1 - x0 > area_w + 1e-6 or y1 - sy0 > area_h + 1e-6:
            past.append(shape.name or "")
    return [LayoutWarning(
        f"the diagram ({w:.2f} x {h:.2f} in) is bigger than {what} it goes in "
        f"({area_w:.2f} x {area_h:.2f} in), and runs past it: {', '.join(past)}",
        tuple(past),
    )]


def _on_kept_placeholders(
    prs: Presentation, layout, layout_name: str, result: LayoutResult, metrics: PilFontMetrics
) -> list[LayoutWarning]:
    """A warning for each placeholder the slide keeps beside the diagram
    (a named layout's title, write_pptx_from_template()) that the diagram
    is on, naming what of it is (issue #29): a Title Slide layout's title,
    say, is where its master's body placeholder is. What counts is what
    find_overlaps() counts as drawn: not an `invis` line, and of an
    `invis` object with no fill only its text, so that a frame to place
    things by doesn't. A line is its bounding box, made TOLERANCE wider
    all round, so that a straight one has an area."""
    if not layout_name:
        return []
    (left, top, _w, _h), _what = _content_area(prs, layout)
    tf = _Transform(_content_bbox(result), 0.0, origin=(left, top))
    drawn = []
    for shape in flatten_shapes(result.shapes):
        if shape.kind in LINE_LIKE:
            x0, y0, x1, y1 = shape.bbox
            seen = shape.sw >= 0 or (shape.closed and shape.fill is not None)
            outline = [(x0 - TOLERANCE, y0 - TOLERANCE, x1 + TOLERANCE, y1 + TOLERANCE)] if seen else []
        elif shape.kind == "text" or (shape.kind != "image" and shape.sw < 0 and shape.fill is None):
            outline = []
        else:
            outline = [shape.bbox]
        texts = [_bounds(outline) for outline in _text_outlines(shape, metrics)]
        rects = [(*tf.point((x0, y1)), *tf.point((x1, y0))) for x0, y0, x1, y1 in outline + texts]
        drawn.append((shape.name or "", rects))
    warnings = []
    for placeholder in layout.iter_cloneable_placeholders():
        rect = None if _is_content(placeholder) else _placeholder_rect(placeholder)
        if rect is None:
            continue
        px0, py0, pw, ph = rect
        on = [name for name, rects in drawn if any(
            min(x1, px0 + pw) - max(x0, px0) > TOLERANCE and min(y1, py0 + ph) - max(y0, py0) > TOLERANCE
            for x0, y0, x1, y1 in rects
        )]
        if on:
            warnings.append(LayoutWarning(
                f"the diagram is on the {placeholder.name!r} placeholder of layout {layout.name!r}, which stays "
                f"on the slide: {', '.join(on)}; choose another layout", tuple(on),
            ))
    return warnings


def write_pptx_from_template(
    result: LayoutResult,
    template_path: str,
    path: str,
    layout_name: str = "",
) -> None:
    """`write_pptx()`, but starting from `template_path`'s theme (docs/
    spec.md SS3.3 rule 1, SS4 `--template`) instead of the built-in
    Office theme, so theme colors and fonts resolve the way the real
    deck will -- both are emitted symbolically either way (never resolved
    to a literal here, see `_apply_run_font`/`Color`), so this needs no
    theme file of its own read at all: the diagram's new slide is simply
    made from the *right* slide layout (`layout_name`, SS3.8) of
    `template_path` itself, so its symbols resolve against that
    template's own theme once the file is reopened.

    The slide is the template's own size, and the diagram goes in its
    content area (SS3.8, _content_area()), its top left at the area's
    top left, so the master's and the layout's own graphics (a title
    rule, a footer) stay where the template has them, clear of it. The
    layout's title comes along when `layout_name` names it, but not its
    content placeholders, whose place the diagram takes, however many it
    has. The default, empty
    `layout_name` brings none: it resolves to a Title and Content layout
    (_resolve_template_layout()) for where its content goes, not for an
    empty title nobody asked for."""
    prs, tmp_path = _open_template_base(template_path)
    try:
        layout = _resolve_template_layout(prs, layout_name)
        (left, top, _w, _h), _what = _content_area(prs, layout)
        slide = prs.slides.add_slide(layout)
        for placeholder in list(slide.placeholders):
            if not layout_name or _is_content(placeholder):
                placeholder.element.getparent().remove(placeholder.element)
        draw_at(slide, result, (left, top))
        prs.save(path)
    finally:
        if tmp_path is not None:
            os.remove(tmp_path)


def draw_at(slide, result: LayoutResult, origin: tuple[float, float], suffix: str = "") -> dict[str, str]:
    """Draw `result` onto `slide`, on top of what it has, with the top
    left of all that is drawn (_content_bbox()) at `origin` (slide
    inches): write_pptx_from_template()'s, and render_into()'s (issue
    #21). Returns _add_all_shapes()'s names."""
    return _add_all_shapes(slide, result.shapes, _Transform(_content_bbox(result), 0.0, origin=origin), suffix)


@dataclass
class SlideSetup:
    """The slide write_pptx() or write_pptx_from_template() puts a diagram
    on, and the theme it's drawn in (slide_setup())."""

    tf: _Transform
    """Where the diagram goes on it, and its size."""
    theme_fonts: ThemeFonts
    theme_colors: dict[str, int]
    placeholders: list[str]
    """The placeholders it keeps beside the diagram."""
    kern_from: float = 12.0
    """The text size, in points, from which its text is kerned
    (master_kern_from())."""


def slide_setup(result: LayoutResult, template_path: str | None = None, layout_name: str = "") -> SlideSetup:
    """The slide write_pptx() or, with `template_path`,
    write_pptx_from_template() would put `result` on: where the diagram
    goes on it, its size, its theme's fonts and colors (those of the master
    owning the layout `layout_name`), and the placeholders it keeps beside
    the diagram -- none on a slide of its own, a layout's title when
    `layout_name` names the layout. Nothing else goes on it."""
    if template_path is None:
        tf = _Transform(_content_bbox(result), _SLIDE_MARGIN)
        return SlideSetup(tf, default_theme_fonts(), default_theme_colors(), [], default_kern_from())
    prs, tmp_path = _open_template_base(template_path)
    try:
        layout = _resolve_template_layout(prs, layout_name)
        (left, top, _w, _h), _what = _content_area(prs, layout)
        tf = _Transform(_content_bbox(result), 0.0, origin=(left, top))
        tf.slide_width, tf.slide_height = Emu(prs.slide_width).inches, Emu(prs.slide_height).inches
        placeholders = []
        if layout_name:
            placeholders = [p.name for p in layout.iter_cloneable_placeholders() if not _is_content(p)]
        master = layout.slide_master
        return SlideSetup(tf, _master_theme_fonts(master), _master_theme_colors(master), placeholders,
                          master_kern_from(master))
    finally:
        if tmp_path is not None:
            os.remove(tmp_path)


def slide_frame(result: LayoutResult, template_path: str | None = None, layout_name: str = "") -> dict:
    """The slide (slide_setup()) for --check: its left and top edges in the
    diagram's own coordinates (inches, y up), its width and height, and the
    placeholders it keeps beside the diagram."""
    setup = slide_setup(result, template_path, layout_name)
    tf = setup.tf
    return {"left": tf.x0 - tf.margin_x, "top": tf.y1 + tf.margin_y,
            "wid": tf.slide_width, "ht": tf.slide_height, "placeholders": setup.placeholders}


def _add_all_shapes(container, shapes: list[Shape], tf: _Transform, suffix: str = "") -> dict[str, str]:
    """Draw every shape in `shapes` into `container` (a Slide, for
    `write_pptx()`, `write_pptx_from_template()` and `render_into()`
    alike), then attach the attached lines' ends (_connect_ends()).

    A "block" shape (docs/spec.md SS3.1) is flattened here -- recursed
    straight into the same `container`/`tf` -- so its children land as
    ordinary, individually-selectable shapes, each keeping its own name
    (`_layout_statements()` has already given every shape, block or not,
    one: its label, or a default "<class> <n>"); the block itself has no
    shape of its own. With `group` (issue #36) it is a PowerPoint group
    of them instead, named as a drawn object is, whose frame is its
    children's, so that nothing in it is moved or scaled (_draw_shapes()).
    No local/nested transform is needed either way: a block's children
    already sit in the *same* global pik coordinate space as everything
    else (`_translate()`, at layout time, already placed them there), so
    `tf` -- the one already in effect for this whole call -- maps them
    correctly without adjustment.

    Each shape's name is its own, with `suffix` after it if given, unless
    a shape `container` already has, or one in its groups, takes it
    (_slide_names()). Returns each drawn shape's own name (Shape.name, as
    object_list() gives it) mapped to the one it got."""
    flat = flatten_shapes(shapes)
    named = flat + _grouped_blocks(shapes)
    names = _slide_names(named, _names_on(container.shapes), suffix)
    drawn: dict[int, object] = {}
    _draw_shapes(container, shapes, tf, drawn, names)
    _connect_ends(flat, drawn)
    return {shape.name or "": names[id(shape)] for shape in named}


def _grouped_blocks(shapes: list[Shape]) -> list[Shape]:
    """The blocks among `shapes`, at any depth, written as a group
    (`group`, issue #36), each of which is named like a drawn object."""
    out = []
    for shape in shapes:
        if shape.kind == "block":
            if shape.group:
                out.append(shape)
            out += _grouped_blocks(shape.sublist)
    return out


def _names_on(shapes) -> set[str]:
    """The names of `shapes`, a slide's, and of the shapes in its groups."""
    names = set()
    for shape in shapes:
        names.add(shape.name)
        if shape.shape_type == MSO_SHAPE_TYPE.GROUP:
            names |= _names_on(shape.shapes)
    return names


def _slide_names(shapes: list[Shape], taken: set[str], suffix: str = "") -> dict[int, str]:
    """The name each of `shapes` (flatten_shapes(), whose names are their
    own, _unique_name()) gets, by id(), on a slide whose shapes have the
    names `taken` (issue #21): its own, with `-<suffix>` after it when a
    suffix is given, or if that, or the name of one of its line's label
    text boxes (_label_name()), is taken, the same with `-2`, `-3`, ...
    after it, the first that's free. The shapes whose names are free keep
    them before any other is given one, so that a diagram's own `Start-2`
    stays that when its `Start` moves on to `Start-3`."""

    def with_labels(shape: Shape, name: str) -> list[str]:
        labels = len(shape.texts) if shape.kind in LINE_LIKE else 0
        return [name, *(_label_name(name, k) for k in range(1, labels + 1))]

    def free(shape: Shape, name: str) -> bool:
        return not any(n in taken for n in with_labels(shape, name))

    def claim(shape: Shape, name: str) -> None:
        names[id(shape)] = name
        taken.update(with_labels(shape, name))

    taken = set(taken)
    names: dict[int, str] = {}
    own = {id(shape): f"{shape.name}-{suffix}" if suffix else shape.name or "" for shape in shapes}
    moved = []
    for shape in shapes:
        if free(shape, own[id(shape)]):
            claim(shape, own[id(shape)])
        else:
            moved.append(shape)
    for shape in moved:
        n = 2
        while not free(shape, f"{own[id(shape)]}-{n}"):
            n += 1
        claim(shape, f"{own[id(shape)]}-{n}")
    return names


def _draw_shapes(
    container, shapes: list[Shape], tf: _Transform, drawn: dict[int, object], names: dict[int, str]
) -> None:
    """_add_all_shapes()'s drawing, recursively; `drawn` maps each Shape
    (by id()) to the PowerPoint shape drawn for it, and `names` to the
    name it gets."""
    for shape in shapes:
        if shape.kind == "block" and shape.group:
            # A PowerPoint group of its objects (issue #36), whose own frame is
            # its children's (chOff and chExt as off and ext), so that nothing
            # in it is moved or scaled. Worked out again once they're all
            # drawn: a connector's and an arc's geometry is rewritten after
            # they're added.
            group = container.shapes.add_group_shape()
            group.name = names[id(shape)]
            _draw_shapes(group, shape.sublist, tf, drawn, names)
            group._element.recalculate_extents()
        elif shape.kind == "block":
            _draw_shapes(container, shape.sublist, tf, drawn, names)
        elif not is_drawn(shape):
            continue
        else:
            if shape.kind in ("line", "arrow", "spline", "arc"):
                drawn[id(shape)] = _add_line_shape(container, shape, tf, names[id(shape)])
            elif shape.kind == "image":
                drawn[id(shape)] = _add_image_shape(container, shape, tf, names[id(shape)])
            else:
                drawn[id(shape)] = _add_block_shape(container, shape, tf, names[id(shape)])
            _link_shape(drawn[id(shape)], shape)


def _connect_ends(shapes: list[Shape], drawn: dict[int, object]) -> None:
    """Attach each attached line's ends (Shape.attached, issue #18) to the
    shapes drawn for their objects: `a:stCxn`/`a:endCxn`, by shape id and
    connection site. Done once everything is drawn, since a line can be
    drawn before an object it attaches to. The ends are already on their
    sites, so they aren't moved, as python-pptx's begin_connect() would
    move them (right only for a rectangle's four sites)."""
    for shape in shapes:
        for end, connect in zip(shape.attached, ("_connect_begin_to", "_connect_end_to")):
            if end is not None:
                obj, idx = end
                getattr(drawn[id(shape)], connect)(drawn[id(obj)], idx)
