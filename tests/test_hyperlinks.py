"""Links (issue #91, docs/spec.md SS3.9): `link` on an object, a click
target in a slide show; `href` on a string, a hyperlink."""

from __future__ import annotations

import pathlib
import re

import pytest
from PIL import Image, ImageChops
from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE
from pptx.opc.constants import RELATIONSHIP_TYPE as RT
from pptx.oxml.ns import qn
from pptx.util import Inches

import pikslide
from pikslide.api import BuildError, build
from pikslide.draw import _pdf_uri, draw
from pikslide.help import layout_error_topics
from pikslide.pik import PikSyntaxError, ast, parse
from pikslide.pik.layout import LayoutError, flatten_shapes, resolve_layout, string_color
from pikslide.pptx_writer import object_list, resolve_for_pptx, write_pptx

_HLINK_COLOR_EXT = "{A12FA001-AC4F-418D-AE19-62706E023703}"


def _layout(text: str):
    return resolve_layout(parse(text))


def _shapes(text: str) -> dict:
    return {s.name: s for s in flatten_shapes(_layout(text).shapes)}


def _deck(text: str, tmp_path: pathlib.Path, base_dir: str | None = None):
    base = base_dir or str(tmp_path)
    result = resolve_for_pptx(parse(text, base_dir=base), base_dir=base)
    out = tmp_path / "out.pptx"
    write_pptx(result, str(out))
    return Presentation(str(out)).slides[0]


def _click(shape):
    """A shape's own `a:hlinkClick`, or None."""
    return shape._element._nvXxPr.cNvPr.find(qn("a:hlinkClick"))


def _run_click(shape, paragraph: int = 0):
    run = shape.text_frame.paragraphs[paragraph].runs[0]
    return run.font._rPr.find(qn("a:hlinkClick"))


def _target(shape, hlink) -> str:
    return shape.part.rels[hlink.get(qn("r:id"))].target_ref


# -- the language -------------------------------------------------------------


def test_href_belongs_to_the_string_before_it_and_link_to_the_object():
    doc = parse('box "Spec" "docs" href "https://example.com/docs" link "#next"\n')
    attrs = doc.statements[0].attributes
    assert [(a.text, a.href) for a in attrs if isinstance(a, ast.TextAttribute)] == [
        ("Spec", None), ("docs", "https://example.com/docs")]
    assert [a.target for a in attrs if isinstance(a, ast.Link)] == ["#next"]


def test_a_statement_that_starts_with_a_linked_string_is_a_linked_text():
    base = parse('"docs" href "https://example.com" at (1, 1)\n').statements[0].base
    assert isinstance(base, ast.TextBase) and base.href == "https://example.com"


@pytest.mark.parametrize("text, message", [
    ('box "a" href "x" href "y"\n', "only one 'href'"),
    ('box link "x" link "y"\n', "only one 'link'"),
    ('box href "x"\n', "'href' is a string attribute"),
    ("box link 3\n", "expected STRING"),
    ("link = 1\n", "reserved word"),
    ("href = 1\n", "reserved word"),
])
def test_what_the_grammar_refuses(text: str, message: str):
    with pytest.raises(PikSyntaxError, match=message):
        parse(text)


@pytest.mark.parametrize("text, message, topic", [
    ('box link ""\n', "'link' needs a target", "link"),
    ('box "a" href " "\n', "'href' needs a target", "href"),
    ('box link "#2nd"\n', "unknown slide '#2nd' after 'link'", "link"),
    ('box "a" href "#0"\n', "unknown slide '#0' after 'href'", "href"),
    ('move link "https://example.com"\n', "'link' on a move", "link"),
    ('text link "https://example.com"\n', "'link' on a text with no strings", "link"),
])
def test_what_the_layout_refuses(text: str, message: str, topic: str):
    with pytest.raises(LayoutError, match=message) as exc:
        _layout(text)
    assert exc.value.line == 1
    assert layout_error_topics(exc.value.message) == [topic]


@pytest.mark.parametrize("target", ["#next", "#previous", "#first", "#last", "#1", "#12",
                                    "https://example.com/a b?q=日本", "mailto:team", "../資料 1.xlsx"])
def test_what_a_link_can_be_to(target: str):
    assert _shapes(f'A: box "a" href "{target}" link "{target}"\n')["A"].link == target


def test_a_text_can_take_its_strings_after_its_link():
    assert _shapes('T: text link "#next" "go on"\n')["T"].link == "#next"


def test_a_linked_string_is_in_the_hyperlink_color_unless_it_has_its_own():
    shape = _shapes('A: box "plain" "link" href "x" "own" href "x" color accent2\n')["A"]
    plain, link, own = (string_color(shape, i) for i in range(3))
    assert plain.theme_slot == "tx1" and link.theme_slot == "hlink" and own.theme_slot == "accent2"


def test_the_prelude_names_the_hyperlink_colors_after_their_slots():
    shape = _shapes('A: box fill hlink stroke hlinkfollowed\n')["A"]
    assert (shape.fill.theme_slot, shape.color.theme_slot) == ("hlink", "folHlink")


def test_a_blocks_link_goes_to_each_object_in_it_without_one_of_its_own():
    shapes = _shapes('[ A: box; B: box link "#first"; [ C: circle ]; move; D: text ] link "https://example.com"\n')
    assert {name: s.link for name, s in shapes.items()} == {
        "A": "https://example.com", "B": "#first", "C": "https://example.com"}


def test_a_web_sites_name_with_no_scheme_is_a_warning():
    warnings = _layout('A: box link "www.example.com"\nbox "b" href "https://www.example.com"\n').warnings
    assert [(w.objects, "https://" in w.message) for w in warnings] == [(("A",), True)]
    # A block's, once, naming the objects it goes to, which --check lists.
    warnings = _layout('B: [ box; box "x" href "www.example.org" ] link "www.example.com"\n').warnings
    assert [(w.message.split()[0], w.objects) for w in warnings] == [
        ("B", ("box 1", "box 2")), ("box", ("box 2",))]


def test_the_old_hyperlink_color_names_say_their_new_ones():
    with pytest.raises(PikSyntaxError, match="the hyperlink color is hlink"):
        parse('box fill link\n')
    with pytest.raises(PikSyntaxError, match="the hyperlink color is hlink"):
        parse('box stroke link\n')
    with pytest.raises(LayoutError, match="followed; it is hlinkfollowed now"):
        _layout("box fill followed\n")
    # One of a diagram's own is its own.
    assert _shapes("followed = red\nA: box fill followed\n")["A"].fill.rgb == 0xFF0000


# -- the deck -----------------------------------------------------------------


def test_an_objects_link_is_its_click_target(tmp_path: pathlib.Path):
    slide = _deck('A: box "API" link "https://example.com/api"\n', tmp_path)
    box = slide.shapes[0]
    hlink = _click(box)
    assert _target(box, hlink) == "https://example.com/api"
    assert box.part.rels[hlink.get(qn("r:id"))].is_external
    assert _run_click(box) is None  # its text is no hyperlink of its own


def test_a_linked_string_is_a_hyperlinked_run(tmp_path: pathlib.Path):
    slide = _deck('A: box "Spec" "docs" href "https://example.com/docs"\n', tmp_path)
    box = slide.shapes[0]
    assert _click(box) is None and _run_click(box, 0) is None
    hlink = _run_click(box, 1)
    assert _target(box, hlink) == "https://example.com/docs"
    # In the hyperlink color, as PowerPoint draws it whatever the run's own.
    fill = box.text_frame.paragraphs[1].runs[0].font._rPr.find(qn("a:solidFill"))
    assert fill.find(qn("a:schemeClr")).get("val") == "hlink"
    assert hlink.find(qn("a:extLst")) is None


def test_a_linked_string_of_its_own_color_keeps_it(tmp_path: pathlib.Path):
    slide = _deck('A: box "docs" href "https://example.com" color accent2\n', tmp_path)
    hlink = _run_click(slide.shapes[0])
    ext = hlink.find(qn("a:extLst")).find(qn("a:ext"))
    assert ext.get("uri") == _HLINK_COLOR_EXT
    assert ext[0].get("val") == "tx"


def test_each_paragraph_ends_in_its_runs_font_linking_nowhere(tmp_path: pathlib.Path):
    # PowerPoint writes an end mark on each paragraph, and a PDF it saves
    # leaves out the hyperlinks of a paragraph without one (checked).
    Image.new("RGB", (20, 10), "red").save(tmp_path / "logo.png")
    slide = _deck('box "Spec" "docs" href "https://example.com/docs" bold\n'
                  'arrow "calls" above href "https://example.com/calls"\n'
                  'image "logo.png" "Logo" href "https://example.com/logo"\n', tmp_path)
    paragraphs = [p for s in slide.shapes if s.has_text_frame for p in s.text_frame.paragraphs]
    assert len(paragraphs) == 4
    for p in paragraphs:
        rPr = p.runs[0].font._rPr
        end = p._p[-1]
        assert end.tag == qn("a:endParaRPr")
        assert end.attrib == rPr.attrib
        assert [c.tag for c in end] == [c.tag for c in rPr if c.tag != qn("a:hlinkClick")]
    assert {p.runs[0].font._rPr.find(qn("a:hlinkClick")) is not None for p in paragraphs} == {False, True}


def test_a_target_is_written_as_given(tmp_path: pathlib.Path):
    slide = _deck('A: box "a" link "../資料 1.xlsx"\n', tmp_path)
    assert _target(slide.shapes[0], _click(slide.shapes[0])) == "../資料 1.xlsx"


@pytest.mark.parametrize("target, jump", [
    ("#next", "nextslide"), ("#previous", "previousslide"), ("#first", "firstslide"), ("#last", "lastslide")])
def test_a_slide_show_jump_needs_no_relationship(tmp_path: pathlib.Path, target: str, jump: str):
    slide = _deck(f'A: box "a" link "{target}" "b" href "{target}"\n', tmp_path)
    box = slide.shapes[0]
    for hlink in (_click(box), _run_click(box, 1)):
        assert hlink.get("action") == f"ppaction://hlinkshowjump?jump={jump}"
        assert hlink.get(qn("r:id")) == ""


def test_a_slide_by_its_number_links_to_that_slide(tmp_path: pathlib.Path):
    slide = _deck('A: box "a" link "#1"\nB: box "b" link "#2" "c" href "#2"\n', tmp_path)
    a, b = slide.shapes
    hlink = _click(a)
    assert hlink.get("action") == "ppaction://hlinksldjump"
    assert a.part.rels[hlink.get(qn("r:id"))].target_part is slide.part
    # The deck has one slide only: a link to another is left out, and its
    # string is in the text color, as one that links nowhere.
    assert _click(b) is None and _run_click(b, 1) is None
    fill = b.text_frame.paragraphs[1].runs[0].font._rPr.find(qn("a:solidFill"))
    assert fill.find(qn("a:schemeClr")).get("val") == "tx1"


def test_a_lines_link_is_on_it_and_on_its_labels(tmp_path: pathlib.Path):
    slide = _deck('L: arrow "calls" above "doc" below href "https://example.com/doc" link "#next"\n', tmp_path)
    line, calls, doc = slide.shapes
    assert [s.name for s in slide.shapes] == ["L", "L text 1", "L text 2"]
    assert all(_click(s).get("action").endswith("nextslide") for s in (line, calls, doc))
    assert _run_click(calls) is None
    assert _target(doc, _run_click(doc)) == "https://example.com/doc"


def test_an_images_link_is_on_it_and_on_its_text(tmp_path: pathlib.Path):
    Image.new("RGB", (20, 10), "red").save(tmp_path / "logo.png")
    slide = _deck('image "logo.png" "Logo" link "https://example.com"\n', tmp_path)
    picture, text = slide.shapes
    assert picture.shape_type == MSO_SHAPE_TYPE.PICTURE
    assert _target(picture, _click(picture)) == _target(text, _click(text)) == "https://example.com"


def test_a_group_holds_no_link_but_its_objects_do(tmp_path: pathlib.Path):
    slide = _deck('G: [ A: box; B: circle ] group link "https://example.com"\n', tmp_path)
    group = slide.shapes[0]
    assert group.shape_type == MSO_SHAPE_TYPE.GROUP
    assert _click(group) is None
    assert [_target(s, _click(s)) for s in group.shapes] == ["https://example.com"] * 2


def test_check_gives_the_links():
    result = resolve_for_pptx(parse('A: box "a" "b" href "#next" link "https://example.com"\nB: box\n'))
    a, b = object_list(flatten_shapes(result.shapes))
    assert (a["link"], a["href"]) == ("https://example.com", [None, "#next"])
    assert "link" not in b and "href" not in b


# -- the command and the library -------------------------------------------------


def test_a_blocks_link_to_another_slide_is_one_warning():
    built = build('B: [ box; box; box ] link "#2"\n', "d.pik", check=True)
    lone = [w for w in built.warnings if "slide 2" in w.message]
    assert [(w.message.split()[0], w.objects) for w in lone] == [("B", ("box 1", "box 2", "box 3"))]


def test_the_command_warns_that_its_deck_has_no_other_slide(tmp_path: pathlib.Path):
    src = 'A: box "a" link "#3" "b" href "#3"\nB: box link "#1"\n'
    built = build(src, "d.pik", check=True)
    lone = [w for w in built.warnings if "slide 3" in w.message]
    assert [w.objects for w in lone] == [("A",)]
    with pytest.raises(BuildError, match="links to slide 3"):
        build(src, "d.pik", output=str(tmp_path / "d.pptx"), template=None, strict=True)


def test_render_into_links_to_the_slide_of_the_deck():
    prs = Presentation()
    first = prs.slides.add_slide(prs.slide_layouts[6])
    second = prs.slides.add_slide(prs.slide_layouts[6])
    result = pikslide.layout(pikslide.parse('A: box "a" link "#2"\n'))
    pikslide.render_into(first, result, origin=(Inches(1), Inches(1)))
    box = first.shapes[0]
    assert box.part.rels[_click(box).get(qn("r:id"))].target_part is second.part
    assert box.part.rels[_click(box).get(qn("r:id"))].reltype == RT.SLIDE


def test_render_into_refuses_a_blocks_link_where_it_is_written():
    prs = Presentation()
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    result = pikslide.layout(pikslide.parse('box\nB: [ box; box ] link "#2"\n'))
    with pytest.raises(pikslide.LayoutError, match="B links to slide 2") as exc:
        pikslide.render_into(slide, result, origin=(Inches(1), Inches(1)))
    assert exc.value.line == 2


def test_render_into_refuses_a_slide_the_deck_lacks_before_drawing_anything():
    prs = Presentation()
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    result = pikslide.layout(pikslide.parse('A: box "a"\nB: box "b" href "#2"\n'))
    with pytest.raises(pikslide.LayoutError, match="B links to slide 2") as exc:
        pikslide.render_into(slide, result, origin=(Inches(1), Inches(1)))
    assert exc.value.line == 2
    assert len(slide.shapes) == 0


# -- --renderer direct ----------------------------------------------------------


def test_a_linked_string_is_underlined():
    # The same text in the same color, once a link: the difference is a
    # level band, as wide as the text, below its baseline.
    def picture(attrs: str) -> Image.Image:
        return draw(resolve_for_pptx(parse(f'text "Hyperlink" {attrs} large\n')))

    plain, linked = picture("color hlink"), picture('href "https://example.com"')
    x0, y0, x1, y1 = ImageChops.difference(plain, linked).getbbox()
    assert y1 - y0 <= 4 and x1 - x0 > 80
    assert linked.getpixel(((x0 + x1) // 2, (y0 + y1) // 2))[2] > 200  # the link's blue


def test_a_string_whose_link_is_left_out_is_drawn_as_plain_text():
    # The command's deck has one slide: a link to another is left out of it.
    def picture(attrs: str) -> Image.Image:
        return draw(resolve_for_pptx(parse(f'text "Slide two" {attrs} large\n')))

    assert ImageChops.difference(picture(""), picture('href "#2"')).getbbox() is None
    assert ImageChops.difference(picture(""), picture('href "#1"')).getbbox() is not None


def test_a_vertical_linked_string_is_underlined_on_its_right():
    def picture(attrs: str) -> Image.Image:
        return draw(resolve_for_pptx(parse(f'box "縦書き" {attrs} vertical fit\n')))

    x0, y0, x1, y1 = ImageChops.difference(picture("color hlink"), picture('href "x"')).getbbox()
    assert x1 - x0 <= 4 and y1 - y0 > 60


def test_the_pdf_links_where_powerpoints_does(tmp_path: pathlib.Path):
    # As PowerPoint's own PDF has them (checked): an object's link, not
    # its strings' too; a slide-show jump to the page, even to a next slide
    # there isn't; no other slide.
    src = ('A: box "a" "a2" href "https://example.com/a2" link "https://example.com/a"\n'
           'arrow "b" href "mailto:team" "b2" below link "#next"\n'
           'box "c" href "#1" "d" href "資料 1.xlsx" "e" href "#2"\n'
           'arrow "f" href "#last"\n')
    pdf = tmp_path / "d.pdf"
    build(src, "d.pik", output=str(tmp_path / "d.pptx"), pdf=str(pdf), renderer="direct")
    data = pdf.read_bytes()
    assert data.startswith(b"%PDF-")
    uris = re.findall(rb"/URI \(([^)]*)\)", data)
    assert sorted(uris) == sorted([b"https://example.com/a", b"%E8%B3%87%E6%96%99%201.xlsx"])
    # The arrow, its two labels, #1 and #last.
    assert len(re.findall(rb"/Dest \[ \d+ 0 R /Fit \]", data)) == 5
    assert data.count(b"/Subtype /Link") == 7


@pytest.mark.parametrize("target, uri", [
    # A file's path: its own `%`, `#` and spaces escaped, `\\` a `/`.
    ("docs\\spec 50% v2#1.pdf", b"docs/spec%2050%25%20v2%231.pdf"),
    ("C:\\x\\y z.pdf", b"file:///C:/x/y%20z.pdf"),
    ("\\\\server\\share\\a.pdf", b"file://server/share/a.pdf"),
    ("../資料 1.xlsx", b"../%E8%B3%87%E6%96%99%201.xlsx"),
    # A URL: its own escapes, query and fragment kept.
    ("https://example.com/a b?q=日本#x", b"https://example.com/a%20b?q=%E6%97%A5%E6%9C%AC#x"),
    ("https://example.com/%E6%97%A5", b"https://example.com/%E6%97%A5"),
    ("mailto:team", b"mailto:team"),
])
def test_the_pdf_links_a_file_or_a_url_by_a_uri(target: str, uri: bytes):
    assert _pdf_uri(target) == uri


def test_the_help_names_both():
    from pikslide.help import llm_text

    text = llm_text()
    assert '\nlink "TARGET": ' in text and '\n"string" href "TARGET": ' in text
