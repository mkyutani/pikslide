"""`pikslide.draw` -- --renderer direct (issue #34): the picture drawn by
pikslide itself. The colors, sizes and shapes checked here are
PowerPoint's own, measured from its pictures; the last test compares
every picture in docs/, which PowerPoint drew, with pikslide's."""

from __future__ import annotations

import pathlib
import re

import pytest
from PIL import Image, ImageChops, ImageDraw, ImageFilter, ImageStat
from pptx import Presentation
from pptx.opc.constants import RELATIONSHIP_TYPE as RT

from pikslide.draw import _dashes, _draw_bullet, _pixels, _wrap, draw
from pikslide.fonts import installed_fonts
from pikslide.pik import parse
from pikslide.pik.layout import preset_of
from pikslide.pik.text_area import text_rect
from pikslide.pptx_writer import FontRun, PilFontMetrics, _text_rects, resolve_for_pptx

DOCS = pathlib.Path(__file__).parent.parent / "docs"


def _draw(src: str, template: str | None = None, base_dir: str = ".") -> Image.Image:
    result = resolve_for_pptx(parse(src, base_dir=base_dir), base_dir=base_dir, template_path=template)
    return draw(result, template, result.layout_name if template else "")


def _at(image: Image.Image, slide_left: float, slide_top: float, x: float, y: float) -> tuple[int, int, int]:
    """The color at diagram point (x, y), on a slide whose top left is at
    (slide_left, slide_top) (--check's `slide`), 200 to the inch."""
    return image.getpixel((int((x - slide_left) * 200), int((slide_top - y) * 200)))


def test_the_picture_is_as_big_as_powerpoints():
    # PowerPoint rounds a slide to 576ths of an inch, then to the pixel.
    assert _pixels(2091689 / 914400, 200) == 458
    assert _pixels(10490968 / 914400, 200) == 2294
    assert _pixels(1.0, 200) == 200


def test_shaded_faces_are_powerpoints():
    # A 0x808080 fill: a lighter face blends white in, a darker one black.
    image = _draw("C: shape can fill 0x808080 stroke invis wid 1 ht 1.5\n"
                  "K: shape cube fill 0x808080 stroke invis wid 1.5 ht 1.2 at (2, 0)\n")
    left, top = -0.65, 0.9  # the slide's top left, in the diagram's own coordinates
    assert _at(image, left, top, 0, 0) == (128, 128, 128)
    assert _at(image, left, top, 0, 0.68) == (179, 179, 179)  # lighten
    assert _at(image, left, top, 2, 0.55) == (153, 153, 153)  # lightenLess
    assert _at(image, left, top, 2.68, 0) == (103, 103, 103)  # darkenLess


@pytest.fixture
def green_template(tmp_path: pathlib.Path) -> str:
    """The built-in theme, with accent1 green."""
    prs = Presentation()
    theme = prs.slide_masters[0].part.part_related_by(RT.THEME)
    theme._blob = re.sub(rb'(<a:accent1>\s*<a:srgbClr val=")[0-9A-Fa-f]{6}', rb"\g<1>00A050", theme.blob)
    path = tmp_path / "green.pptx"
    prs.save(str(path))
    return str(path)


def test_theme_colors_are_the_templates_lighter_and_darker_as_powerpoint_has_them(green_template: str):
    image = _draw('A: box fill accent1 lighter 60% wid 1 ht 0.5\nB: box fill accent1 darker 25% wid 1 ht 0.5 at (0, -1)\n',
                  template=green_template)
    assert image.size == (2000, 1500)  # the template's slide, 10 x 7.5in
    # The diagram's top left at the content area's: (0.5in, 1.75in) on this slide.
    assert image.getpixel((int(1.0 * 200), int(2.0 * 200))) == (115, 255, 185)
    assert image.getpixel((int(1.0 * 200), int(3.0 * 200))) == (0, 120, 60)


def test_lines_are_the_templates_text_color_by_default(tmp_path: pathlib.Path):
    # Issue #66: `stroke` is text1, so a template's dark blue text color
    # draws the lines.
    prs = Presentation()
    theme = prs.slide_masters[0].part.part_related_by(RT.THEME)
    theme._blob = re.sub(rb"<a:dk1>.*?</a:dk1>", rb'<a:dk1><a:srgbClr val="1F3864"/></a:dk1>', theme.blob, flags=re.S)
    path = tmp_path / "blue.pptx"
    prs.save(str(path))
    image = _draw("box wid 1 ht 0.5 stroke thickness 0.1\n", template=str(path))
    # The box's left side, at the content area's left, 0.5in, halfway down from its top, 1.75in.
    assert image.getpixel((int(0.5 * 200), int(2.0 * 200))) == (0x1F, 0x38, 0x64)


@pytest.mark.parametrize("cls", ["line", "spline"])
def test_a_closed_line_is_filled(cls: str):
    # Issue #53: under its line, as PowerPoint fills the freeform; the
    # picture's middle is the square's.
    image = _draw(f"{cls} from (0, 0) right 1 then up 1 then left 1 close fill 0x808080\n")
    assert image.getpixel((image.width // 2, image.height // 2)) == (128, 128, 128)


def test_an_arrowhead_is_sized_as_powerpoint_sizes_it():
    # A 0.015in line's medium head: three times 0.7mm wide and long.
    image = _draw("line right 1 ->\n").convert("L")
    w, h = image.size
    tip = max(x for x in range(w) for y in range(h) if image.getpixel((x, y)) < 128)
    head = [sum(1 for y in range(h) if image.getpixel((x, y)) < 128) for x in range(tip - 30, tip + 1)]
    size = 3 * 0.7 / 25.4 * 200
    assert max(head) == pytest.approx(size, abs=2)  # its width
    # its length: as wide as it is long, so wider than 4 pixels for all but 4
    assert sum(1 for n in head if n > 4) == pytest.approx(size - 4, abs=2)


@pytest.mark.parametrize("size, back, across", [("small", 3.46, 1.75), ("", 4.49, 2.25), ("large", 6.04, 3.0)])
def test_an_open_arrowhead_is_sized_as_powerpoint_sizes_it(size: str, back: float, across: float):
    # Issue #83: how far back from its tip and across from the line's
    # axis a 0.2in line's open head reaches, in line widths, round ends
    # and all, as PowerPoint draws it -- bigger than its triangle.
    image = _draw(f"box wid 3 ht 2 stroke invis with .w at (0, 0)\n"
                  f"line from (0, 0) right 3 end open {size} stroke thickness 0.2\n").convert("L")
    w, h = image.size
    dark = [(x, y) for x in range(w) for y in range(h) if image.getpixel((x, y)) < 128]
    start = min(x for x, _ in dark)
    body = [y for x, y in dark if x == start + 20]
    lw, axis = len(body), (min(body) + max(body) + 1) / 2
    arm = [(x, y) for x, y in dark if y < min(body)]
    tip = max(x for x, _ in dark) + 1
    assert lw == 40
    assert (tip - min(x for x, _ in arm)) / lw == pytest.approx(back, abs=0.05)
    assert (axis - min(y for _, y in arm)) / lw == pytest.approx(across, abs=0.05)


def test_a_turned_shape_is_drawn_turned():
    image = _draw("shape rect wid 1 ht 0.2 fill black rotate 90\n").convert("L")
    dark = [(x, y) for x in range(image.width) for y in range(image.height) if image.getpixel((x, y)) < 128]
    xs, ys = [x for x, _ in dark], [y for _, y in dark]
    assert max(ys) - min(ys) > 3 * (max(xs) - min(xs))


def test_text_is_drawn_inside_its_box():
    image = _draw('box "Hello" wid 1 ht 0.5 stroke invis\n').convert("L")
    dark = [(x, y) for x in range(image.width) for y in range(image.height) if image.getpixel((x, y)) < 128]
    # the slide is 1.3 x 0.8in: the box's 1 x 0.5 inside a 0.15in margin
    assert dark and all(30 <= x < 230 and 30 <= y < 130 for x, y in dark)


def test_text_is_drawn_with_no_font_file_at_all(monkeypatch):
    # A bare container: Pillow's own font measures and draws it, and the
    # warning says so, rather than the text going missing.
    import pikslide.pptx_writer
    from pikslide.fonts import FontIndex

    # over conftest's, which finds the Office theme's fonts anyway
    monkeypatch.setattr(pikslide.pptx_writer, "installed_fonts", lambda: FontIndex(dirs=[]))
    monkeypatch.setattr(pikslide.pptx_writer, "_MEASURE_FONT_CANDIDATES", [])
    result = resolve_for_pptx(parse('box "Hello" fit stroke invis\n'))
    assert any("Pillow's own font" in s for s in result.stand_ins)
    image = draw(result).convert("L")
    assert sum(1 for v in image.get_flattened_data() if v < 128) > 100


def test_a_lines_baseline_is_its_fonts_lines_laid_over_one_another():
    # issue #51: each font's line split at its own baseline, laid over the
    # others', and scaled back to 1.2 times the size -- Calibri's 0.936 and
    # MS PGothic's 1.031 give 0.955, where PowerPoint has it (checked).
    from pikslide.draw import _line_ratio

    assert _line_ratio([0.936]) == 0.936
    assert _line_ratio([0.936, 1.031]) == pytest.approx(0.9554, abs=1e-4)
    assert _line_ratio([1.031, 0.936, 1.031]) == _line_ratio([0.936, 1.031])
    assert _line_ratio([]) == 0.96


def test_a_line_with_east_asian_text_is_set_by_both_its_fonts(tmp_path):
    # issue #51: text with East Asian characters, marked with its language,
    # sets its lines by its Latin font and its East Asian one, whichever
    # its characters are in; Latin text by its Latin font alone (checked).
    import shutil

    from pikslide.fonts import FontIndex, ThemeFonts
    from pikslide.pptx_writer import PilFontMetrics

    dejavu = pathlib.Path("/usr/share/fonts/truetype/dejavu")
    if not all((dejavu / f).exists() for f in ("DejaVuSans.ttf", "DejaVuSerif.ttf")):
        pytest.skip("DejaVu Sans and Serif not installed")
    for name in ("DejaVuSans.ttf", "DejaVuSerif.ttf"):
        shutil.copy(dejavu / name, tmp_path / name)
    theme = ThemeFonts(minor_latin="DejaVu Sans", minor_scripts={"Jpan": "DejaVu Serif"})
    metrics = PilFontMetrics(theme_fonts=theme, font_index=FontIndex(dirs=[str(tmp_path)]))

    def fonts(text: str) -> set[str]:
        return {pathlib.Path(path).name for path, _index in metrics.line_faces(text, [], "", 80)}

    assert fonts("Latin Text") == {"DejaVuSans.ttf"}
    assert fonts("日本語のテキスト") == fonts("日本語 Text") == {"DejaVuSans.ttf", "DejaVuSerif.ttf"}


def test_text_is_drawn_where_fit_set_it_kerned_from_12pt():
    # issue #49: each character where PowerPoint sets it, raqm or not --
    # kerned at 12pt and more, as the built-in template's text style says.
    from pikslide.fonts import glyph_metrics, installed_fonts

    face = installed_fonts().find("DejaVu Sans")
    if face is None:
        pytest.skip("DejaVu Sans not installed")
    glyphs = glyph_metrics(face.path, face.index)
    for pt, kern in ((10.5, False), (40, True)):
        image = _draw(f'medium = {pt}pt\ntypeface = "DejaVu Sans"\ntext "AVAVAVAV" ljust at (0, 0)\n').convert("L")
        left, _top, right, _bottom = ImageChops.invert(image).getbbox()
        kerned, plain = (sum(glyphs.advances("AVAVAVAV", k)) * pt / 72 * 200 for k in (True, False))
        assert abs((right - left) - (kerned if kern else plain)) < (plain - kerned) / 4


def test_east_asian_text_is_drawn_in_the_theme_font_for_its_language(monkeypatch):
    # issue #44: an object's text, and a line's label, in the `lang` it was
    # written with -- here simplified Chinese, the theme's 宋体.
    import pikslide.pptx_writer

    result = resolve_for_pptx(parse('lang = "zh-CN"\nbox "北京"\narrow "臺北"\n'))
    asked = []

    class Recording:
        def find(self, family, bold=False, italic=False):
            asked.append(family)
            return None

    monkeypatch.setattr(pikslide.pptx_writer, "installed_fonts", Recording)
    draw(result)
    assert "宋体" in asked and "ＭＳ Ｐゴシック" not in asked


def test_a_bold_with_no_bold_face_is_emboldened_as_powerpoint_does_it(monkeypatch, tmp_path):
    # BIZ UD明朝 Medium has no bold: PowerPoint draws its strokes thicker,
    # to the right, as wide as before. DejaVu Sans with its bold face left
    # out stands in for it.
    import shutil

    import pikslide.pptx_writer
    from pikslide.fonts import FontIndex

    regular = pathlib.Path("/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf")
    if not regular.exists():
        pytest.skip("DejaVu Sans not installed")
    shutil.copy(regular, tmp_path / regular.name)
    monkeypatch.setattr(pikslide.pptx_writer, "installed_fonts", lambda: FontIndex(dirs=[str(tmp_path)]))

    def ink(flag: str) -> tuple[int, int, int]:
        image = _draw(f'medium = 40pt\ntypeface = "DejaVu Sans"\ntext "lllll" {flag} ljust at (0, 0)\n').convert("L")
        dark = [(x, y) for x in range(image.width) for y in range(image.height) if image.getpixel((x, y)) < 128]
        return len(dark), min(x for x, _ in dark), max(x for x, _ in dark)

    (plain, left, right), (bold, bold_left, bold_right) = ink(""), ink("bold")
    assert bold > plain * 1.1
    assert bold_left == pytest.approx(left, abs=1)  # grown to the right
    assert bold_right - right == pytest.approx(40 / 72 * 200 / 55, abs=1.5)


def test_vertical_text_is_drawn_in_a_column():
    image = _draw('box "店頭業務" vertical fit stroke invis\n').convert("L")
    dark = [(x, y) for x in range(image.width) for y in range(image.height) if image.getpixel((x, y)) < 128]
    xs, ys = [x for x, _ in dark], [y for _, y in dark]
    assert max(ys) - min(ys) > 2.5 * (max(xs) - min(xs))


class _Font:
    """Ten pixels to a character."""

    def getlength(self, text: str) -> float:
        return 10.0 * len(text)


def _lines(text: str, width: float) -> list[str]:
    font = _Font()
    return ["".join(run.text for run in line) for line in _wrap([FontRun(text, font, None, False)], width)]


def test_text_wraps_after_a_space_between_east_asian_characters_or_in_a_word_too_long():
    assert _lines("one two three", 75) == ["one two", "three"]
    assert _lines("日本語の文", 30) == ["日本語", "の文"]
    assert _lines("abcdefgh", 30) == ["abc", "def", "gh"]
    # Japanese line breaking: ー never starts a line, so ロ goes along with it;
    # 「 never ends one
    assert _lines("業務フロー", 40) == ["業務フ", "ロー"]
    assert _lines("abc「de", 40) == ["abc", "「de"]


def test_a_line_breaks_where_powerpoint_breaks_it():
    # Issue #115, each checked in PowerPoint. One comma or full stop hangs
    # past the end of a line, and no other mark.
    assert _lines("あああああ。いい", 50) == ["あああああ。", "いい"]
    assert _lines("ああああ」。いい", 50) == ["ああああ」。", "いい"]
    assert _lines("あああああ」いい", 50) == ["ああああ", "あ」いい"]
    # Marks that can't start a line stay together with what is before them.
    assert _lines("ああああ。」いい", 50) == ["あああ", "あ。」いい"]
    assert _lines("ああああ）、いい", 40) == ["あああ", "あ）、い", "い"]
    # A Latin mark can't start one either, after an East Asian character.
    assert _lines("ああああは.pik", 50) == ["ああああ", "は.pik"]
    # After a hyphen; and no comma hangs on a Latin word that can move.
    assert _lines("aa-bb-cccccc", 80) == ["aa-bb-", "cccccc"]
    assert _lines("aa bbb, cc", 60) == ["aa", "bbb,", "cc"]


def test_dashes():
    pieces = _dashes([(0.0, 0.0), (10.0, 0.0), (10.0, 10.0)], 4.0, 3.0)
    assert [p[0] for p in pieces] == [(0, 0), (7, 0), (10, 4.0)]
    assert pieces[1] == [(7, 0), (10, 0), (10, 1.0)]  # round the corner


# ---------------------------------------------------------------------------
# docs/: PowerPoint's pictures
# ---------------------------------------------------------------------------

_DOCS_PICTURES = sorted(p for p in DOCS.rglob("*.pik") if p.with_suffix(".png").exists())


def _docs_fonts_installed() -> bool:
    index = installed_fonts()
    return all(index.find(family) is not None for family in ("Calibri", "ＭＳ Ｐゴシック"))


@pytest.mark.skipif(not _docs_fonts_installed(), reason="docs/ was drawn in Calibri and MS PGothic, not installed here")
@pytest.mark.parametrize("pik", _DOCS_PICTURES, ids=lambda p: f"{p.parent.name}/{p.stem}")
def test_docs_pictures_are_drawn_as_powerpoint_drew_them(pik: pathlib.Path):
    # Blurred a little, so that a line a pixel apart or an edge smoothed
    # another way counts for little; then the mean difference, and the
    # worst 40-pixel square's, where something missing or misplaced shows.
    # Each is a fraction of 255; today's are at most 2.5 and 15 (a star's
    # points, which PowerPoint mitres and this rounds, and dashes).
    mine = _draw(pik.read_text(encoding="utf-8"), base_dir=str(pik.parent))
    powerpoint = Image.open(pik.with_suffix(".png")).convert("RGB")
    assert mine.size == powerpoint.size
    a, b = (im.convert("L").filter(ImageFilter.GaussianBlur(2)) for im in (powerpoint, mine))
    diff = ImageChops.difference(a, b)
    assert ImageStat.Stat(diff).mean[0] < 4
    worst = max(ImageStat.Stat(diff.crop((x, y, x + 40, y + 40))).mean[0]
                for x in range(0, diff.width, 40) for y in range(0, diff.height, 40))
    assert worst < 22


@pytest.mark.parametrize("src", [
    'box "one" "two" small {} wid 1 ht 1',
    'box "one two three four five" wrap {} wid 0.8 ht 1.5',
    'box "a" "b" "c" "d" {} wid 1 ht 0.3',  # taller than the box
    'diamond "one" {} wid 1.5 ht 1.4',
    'cylinder "one" {} wid 1 ht 1.2',
    'oval "one" {} wid 1 ht 1.4',
    'shape downArrowCallout "one" {} wid 1.2 ht 1.2',
    'shape triangle "one" {} wid 1.4 ht 1.4 flipV',
])
@pytest.mark.parametrize("name", ["top", "bottom"])
def test_text_at_the_top_or_the_bottom_is_drawn_where_the_warnings_take_it_to_be(src, name):
    # Issue #116: vmargin in from the end of the text area, checked in
    # PowerPoint; too tall for it, running out at the other end.
    [shape] = resolve_for_pptx(parse(src.format(name) + "\n")).shapes
    metrics = PilFontMetrics()
    rects = _text_rects(shape, metrics)
    top, bottom = shape.cy + shape.h / 2 - rects[0][3], shape.cy + shape.h / 2 - rects[-1][1]
    left, t, right, b = text_rect(preset_of(shape), shape.w, shape.h, {"adj": 50000} if shape.kind == "oval" else {})
    at_top = name == "top"
    if shape.flip_v:
        t, b, at_top = shape.h - b, shape.h - t, not at_top
    if at_top:
        assert top == pytest.approx(t + 0.05)
    else:
        assert bottom == pytest.approx(b - 0.05)
    # The text drawn in red: the middle of its ink, below the outline's top.
    image = _draw("color = 0xff0000\n" + src.format(name) + "\n")
    red, _green, blue = image.split()
    outline = red.point(lambda v: 255 if v < 100 else 0).getbbox()
    ink = ImageChops.subtract(red, blue).point(lambda v: 255 if v > 150 else 0).getbbox()
    assert ((ink[1] + ink[3]) / 2 - outline[1]) / 200 == pytest.approx((top + bottom) / 2, abs=0.06)


def test_the_first_line_of_an_item_can_be_shorter_than_the_rest():
    font = _Font()
    runs = [FontRun("one two three four", font, None, False)]
    assert ["".join(run.text for run in line) for line in _wrap(runs, 100, first=60)] == ["one", "two three", "four"]


@pytest.mark.parametrize("kind", ["", "circle", "square", "box", "diamond", "arrow", "check"])
def test_a_bullet_whose_font_is_missing_has_a_stand_in(kind):
    # Issue #118: at the left of the baseline, within its indent.
    image = Image.new("RGB", (100, 100), "white")
    _draw_bullet(ImageDraw.Draw(image), (10, 60), kind, 40, (0, 0, 0))
    x0, y0, x1, y1 = ImageChops.invert(image).getbbox()
    assert 10 <= x0 < x1 <= 10 + 40 * 0.95 and 25 <= y0 < y1 <= 62


def test_transparent_fills_are_blended_as_powerpoint_blends_them():
    # Issue #119: PowerPoint's own colors, from its picture of the same.
    image = _draw("circle rad 0.6 fill accent1 transparent 50% stroke invis at (0, 0)\n"
                  "circle rad 0.6 fill accent2 transparent 50% stroke invis at (0.6, 0)\n"
                  "circle rad 0.6 fill accent3 transparent 30% stroke invis at (0.3, -0.55)\n"
                  "box wid 1 ht 1 fill accent1 lighter 60% transparent 40% stroke invis at (2, 0)\n"
                  "shape cube fill 0x808080 transparent 50% stroke invis wid 1.2 ht 1.2 at (4, 0)\n"
                  "shape can fill 0x808080 transparent 50% stroke invis wid 1 ht 1.4 at (5.5, 0)\n"
                  "line from (6.5, -0.6) right 1 then up 1.2 then left 1 close fill accent4 transparent 50% stroke invis\n"
                  "shape smileyFace fill 0x808080 transparent 50% wid 1.2 ht 1.2 at (8.4, 0)\n")
    for (x, y), color in {
        (-0.4, 0.1): (167, 192, 222), (0.3, 0.35): (179, 136, 150), (0.3, -0.15): (162, 172, 107),
        (0.3, -0.95): (185, 207, 138), (1.6, 0.3): (213, 225, 239),
        (3.8, -0.2): (191, 191, 191), (3.9, 0.5): (204, 204, 204), (4.5, 0.1): (179, 179, 179),
        (5.5, 0.6): (217, 217, 217), (7, 0): (191, 177, 208),
        (8.2, 0.2): (147, 147, 147),  # an eye, over the face
    }.items():
        assert _at(image, -0.75, 0.85, x, y) == pytest.approx(color, abs=1), (x, y)
