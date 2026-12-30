"""`pikslide --help TOPIC` (src/pikslide/help.py)."""

from __future__ import annotations

import pytest

from pikslide import main
from pikslide.help import (_SHAPE_DOCS, _VARIABLE_DOCS, ENTRIES, _css_colors,
                           _Style, prelude_values, render)
from pikslide.pik import parse
from pikslide.pik.layout import PRESET_NAMES, THEME_SLOTS, resolve_layout
from pikslide.pik.tokens import CLASS_NAMES, KEYWORDS
from pikslide.pptx_writer import default_theme_colors

PLAIN = _Style(tty=False)


@pytest.mark.parametrize("word", sorted(set(KEYWORDS) | CLASS_NAMES))
def test_every_reserved_word_has_a_help_entry(word: str):
    assert any(word in e.names for e in ENTRIES), f"no --help entry for {word!r}"


def test_every_built_in_variable_is_described():
    colors = set(_css_colors())
    missing = [n for n, v in prelude_values().items()
               if n not in colors and not v.startswith("theme ") and n not in _VARIABLE_DOCS]
    assert missing == []


def test_color_name_help_shows_the_color_and_where_it_goes():
    text = render("cyan", PLAIN)
    assert text.startswith("CYAN — a named color")
    assert "cyan = 0x00ffff" in text and "fill cyan" in text and "--help colors" in text


def test_theme_color_help_shows_the_built_in_theme_rgb():
    text = render("accent1", PLAIN)
    assert 'accent1 = theme "accent1"' in text and "0x4f81bd with no --template" in text
    # a variable naming another color is followed to it
    assert 'primary = text2 = theme "tx2"' in render("primary", PLAIN)


def test_built_in_theme_has_every_theme_slot():
    assert sorted(default_theme_colors()) == sorted(THEME_SLOTS.values())


def test_every_preset_shape_is_described():
    assert sorted(_SHAPE_DOCS) == sorted(PRESET_NAMES.values())


def test_shapes_help_describes_each_shape():
    text = render("shapes", PLAIN)
    assert f"Preset shapes ({len(PRESET_NAMES)})" in text
    assert "callout1" in text and "leader line" in text


def test_shape_name_is_a_help_topic():
    text = render("Callout1", PLAIN)
    assert text.startswith("callout1 — ")
    assert "[Label:] shape callout1 [attribute ...]" in text and "leader line" in text
    # "as callout1, but ...": points back at the shape it's described by
    assert "--help callout1, --help shape" in render("callout2", PLAIN)


def test_a_shapes_help_lists_its_handles():
    text = render("rightArrow", PLAIN)
    assert "adjust shaft.width L  the shaft's width: a length, or a % of the height" in text
    assert "adjust adj2 V         50000 by default (100000 for 1)" in text
    assert "tip at P       where the leader line ends" in render("callout2", PLAIN)
    assert "HANDLES\n    none\n" in render("rect", PLAIN)


def test_class_entry_wins_over_a_preset_of_the_same_name():
    assert render("ellipse", PLAIN).startswith("ELLIPSE")


# The names the entries' examples refer to.
_EXAMPLE_PRELUDE = """\
A: box at (0, 0)
B: box at (3, 1)
Web: box at (5, 0)
Row: [ box "a"; box "b" ] at (2, -2)
line from A to B
"""


@pytest.mark.parametrize(
    "entry", [e for e in ENTRIES if e.example and e.names[0] not in ("image", "include")], ids=lambda e: e.names[0]
)
def test_entry_example_lays_out(entry):
    resolve_layout(parse(_EXAMPLE_PRELUDE + entry.example + "\n"))


def test_class_help_shows_synopsis_attributes_and_prelude_defaults():
    text = render("box", PLAIN)
    assert "[Label:] box [attribute ...]" in text
    assert "ATTRIBUTES" in text and "fill C" in text
    assert f"boxwid = {prelude_values()['boxwid']}" in text


def test_color_help_lists_the_color_names():
    text = render("color", PLAIN)
    assert "aliceblue" in text and "accent1" in text


@pytest.mark.parametrize("topic", ["intro", "llm", "keywords", "classes", "attributes", "flags",
                                   "colors", "shapes", "variables", "prelude", "boxwid", "NE", "Arrow",
                                   "wedgeRectCallout", "template", "settings", "vmargin"])
def test_topics_render(topic: str):
    assert render(topic, PLAIN)


def test_plain_output_has_no_escape_codes():
    assert "\033" not in render("colors", PLAIN)
    assert "\033" in render("colors", _Style(tty=True))


def test_cli_help_topic(monkeypatch, capsys):
    monkeypatch.setattr("sys.argv", ["pikslide", "--help", "chop"])
    with pytest.raises(SystemExit) as exc:
        main()
    assert exc.value.code == 0
    assert capsys.readouterr().out.startswith("CHOP")


def test_llm_holds_every_entry_once_a_line():
    text = render("llm", PLAIN)
    lines = text.split("\n")
    keywords = lines[lines.index("KEYWORDS") + 1:]
    from pikslide.help import _LLM_COVERED

    for entry in ENTRIES:
        if entry.names[0] in _LLM_COVERED:  # left out, another entry giving it
            cover = _LLM_COVERED[entry.names[0]]
            covers = [line for line in keywords if line.startswith((f"{cover}:", f"{cover} ", f"[Label:] {cover} "))]
            assert len(covers) == 1 and f" {entry.names[0]} " in covers[0]
            continue
        # its synopsis, or a class's name where that is just `[Label:] CLASS [attribute ...]`
        head = (entry.names[0] if entry.synopsis == (f"[Label:] {entry.names[0]} [attribute ...]",)
                else " | ".join(entry.synopsis) or entry.names[0])
        assert sum(line.startswith(f"{head}:") or line.startswith(f"{head} (also ") for line in keywords) == 1
        from pikslide.help import _LLM_SUMMARY_LEFT_OUT

        assert (entry.summary in text or entry.summary in (f"a {entry.names[0]}", f"an {entry.names[0]}")
                or entry.names[0] in _LLM_SUMMARY_LEFT_OUT)
    assert "[Label:] box [attribute ...]" not in text
    assert '\n[Label:] image "PATH" [attribute ...]: ' in text
    # the classes' shared ATTRIBUTES once, under the first, naming the others
    assert text.count('text: "string" [flag ...] ..., ljust, rjust, top, bottom;') == 1
    assert text.count('text: "string" [flag ...] ..., ljust, rjust, aligned;') == 1
    assert "--help flags" not in text and "--help arrowheads" not in text
    assert "Attributes (also circle, ellipse, " in text and "Attributes (also arrow, spline, " in text
    # each example on its line, its statements joined by `;`, as a program
    # may be (include's reads a file that isn't there)
    for entry in ENTRIES:
        if entry.example and entry.names[0] != "include":
            parse("; ".join(entry.example.splitlines()))
    # no blank lines, and the CSS names and the template page pointing to their help
    assert "\n\n" not in text
    assert "CSS color names" in text
    assert "aliceblue" not in text
    # nor what plain --help, read before it, says: the usage, the options, the topics
    assert "[--png" not in text and "--help template" not in text and "--help shapes" not in text
    assert "GOING FURTHER" not in text


def test_every_description_has_a_terse_one_for_an_llm():
    # --help llm has descriptions of its own, for an LLM (_LLM_BODIES): one
    # for each entry that has one, and none for an entry that doesn't.
    from pikslide.help import _LLM_BODIES

    assert set(_LLM_BODIES) == {e.names[0] for e in ENTRIES if e.body}
    text = render("llm", PLAIN)
    assert all(f" {body} " in text or f" {body}\n" in text for body in _LLM_BODIES.values() if body)


def test_llm_names_the_presets_as_st_shapetype_but_its_lines():
    # ECMA-376's ST_ShapeType has 187 names: the presets are all but the
    # lines (_NON_PRESETS), which --help llm names instead of the presets.
    from pikslide.help import _NON_PRESETS

    assert not {name.lower() for name in _NON_PRESETS} & set(PRESET_NAMES)
    assert len(PRESET_NAMES) + len(_NON_PRESETS) == 187
    text = render("llm", PLAIN)
    assert "ST_ShapeType" in text
    assert "wedgeRoundRectCallout" not in text


def test_llm_gives_every_variable_its_value():
    from pikslide.help import prelude_values

    text = render("llm", PLAIN)
    from pikslide.help import _LLM_VARIABLES_LEFT_OUT

    assert all(f"{name} = {value}" in text for name, value in prelude_values().items()
               if name in _VARIABLE_DOCS and name not in _LLM_VARIABLES_LEFT_OUT)
    assert not any(f"{name} = " in text for name in _LLM_VARIABLES_LEFT_OUT)


def test_llm_fits_in_one_command_output():
    # Claude Code returns up to about 30,000 characters of a command's
    # output as it is; past that, it saves it to a file for the LLM to read
    # back, at more tokens. The room left is for a command run alongside.
    assert len(render("llm", PLAIN)) < 28_000


@pytest.mark.parametrize("columns", ["60", "200"])
def test_llm_is_the_same_bytes_whatever_the_terminal(monkeypatch, capsys, columns: str):
    monkeypatch.setenv("COLUMNS", columns)
    monkeypatch.setattr("sys.argv", ["pikslide", "--help", "llm"])
    with pytest.raises(SystemExit):
        main()
    assert capsys.readouterr().out == render("llm", _Style(tty=True, width=int(columns)))


def test_cli_help_alone_shows_usage_and_topics(monkeypatch, capsys):
    monkeypatch.setattr("sys.argv", ["pikslide", "-h"])
    main()
    out = capsys.readouterr().out
    assert "usage: pikslide" in out and "Help topics" in out


def test_cli_help_unknown_topic_suggests(monkeypatch, capsys):
    monkeypatch.setattr("sys.argv", ["pikslide", "--help", "colr"])
    with pytest.raises(SystemExit) as exc:
        main()
    assert exc.value.code == 1
    assert "did you mean color" in capsys.readouterr().err


def test_intro_example_lays_out_and_intro_is_listed():
    from pikslide.help import INTRO_EXAMPLE, topics_text

    resolve_layout(parse(INTRO_EXAMPLE + "\n"))
    assert "intro" in topics_text()
    assert INTRO_EXAMPLE.splitlines()[0] in render("intro", PLAIN)


@pytest.mark.parametrize(
    ("line", "near", "expected"),
    [
        ("box colr red", "red", ["box"]),
        ("Web: arrow from A too B", "too", ["arrow"]),
        ("box at 1 chop chop", "chop", ["box", "chop"]),
        ("zzz", "zzz", ["keywords"]),
    ],
)
def test_syntax_error_topics(line, near, expected):
    from pikslide.help import syntax_error_topics

    assert syntax_error_topics(line, near) == expected


@pytest.mark.parametrize(
    "message",
    [
        "no slide layout named 'Nope' in this template; it has: ...",
        "2 slide layouts in this template are named 'Title Only': ...",
        "'layout' can only be set in a template's settings file, not in a program ...",
    ],
)
def test_template_errors_point_to_the_template_topic(message: str):
    from pikslide.help import layout_error_topics

    assert layout_error_topics(message) == ["template"]
    assert render("template", PLAIN).startswith("TEMPLATE")


def test_errors_point_to_help(monkeypatch, capsys, tmp_path):
    import json

    src = tmp_path / "d.pik"
    src.write_text("box fill blu\n", encoding="utf-8")
    monkeypatch.setattr("sys.argv", ["pikslide", str(src), str(tmp_path / "d.pptx")])
    with pytest.raises(SystemExit):
        main()
    assert "see: pikslide --help variables, pikslide --help colors" in capsys.readouterr().err

    src.write_text("box colr red\n", encoding="utf-8")
    monkeypatch.setattr("sys.argv", ["pikslide", str(src), "--check"])
    with pytest.raises(SystemExit):
        main()
    assert json.loads(capsys.readouterr().out)["errors"][0]["help"] == ["pikslide --help box"]
