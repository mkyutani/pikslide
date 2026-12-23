# pikslide

pikslide draws a diagram written as text into a PowerPoint slide.

The text, a `.pik` file, places shapes one after another and refers to
them by name, with no coordinates to work out. The slide it becomes is
made of **native, editable PowerPoint shapes**, colored by the deck's
theme: a person can select, move and restyle each one afterwards.

Text an LLM can write, and a slide a person can finish: pikslide is made
for drawing with an LLM, with you in the loop.

![overview.png: An LLM writes a .pik, and pikslide draws it into PowerPoint](https://raw.githubusercontent.com/mkyutani/pikslide/main/docs/examples/overview.png)

1. You prompt the LLM, and it writes a `.pik`.
2. pikslide renders the `.pik` to a `.pptx` and, with `--png`, to a
   `.png` as well.
3. You edit the `.pptx` in PowerPoint and hand it back to the LLM with
   your next prompt. The LLM carries your edits into the `.pik`, so the
   next render keeps them: each shape in the `.pptx` is named after its
   label in the `.pik`, so the two match up.
4. Or skip PowerPoint: tell the LLM what to change, or edit the `.pik`
   yourself.

The picture above is pikslide's own,
[docs/examples/overview.pik](https://github.com/mkyutani/pikslide/blob/main/docs/examples/overview.pik):

```pikslide
boxwid = 1.2in
LLM: box "LLM" fill accent1 lighter 60%
arrow "writes" above
Pik: shape flowChartDocument ".pik"
arrow "pikslide" above
Pptx: box "PowerPoint" bold color bg1 fill accent1
```

Claude Code drew four slides this way, each in one run from one prompt,
shown with it:
[an expense claim's approval](https://github.com/mkyutani/pikslide/blob/main/docs/examples/expense-approval.md),
[a product launch](https://github.com/mkyutani/pikslide/blob/main/docs/examples/product-launch.md),
[an outage's response](https://github.com/mkyutani/pikslide/blob/main/docs/examples/incident-response.md)
and [the citric acid cycle](https://github.com/mkyutani/pikslide/blob/main/docs/examples/citric-acid-cycle.md).
[docs/](https://github.com/mkyutani/pikslide/tree/main/docs) has
a [tutorial](https://github.com/mkyutani/pikslide/tree/main/docs/tutorial)
and more examples, and `pikslide --help recipes` a recipe for each kind
of diagram.

## Install

pikslide needs Python 3.12+. Install it from PyPI as a standalone
`pikslide` command:

```sh
uv tool install pikslide
# or
pipx install pikslide
# or, into the current virtual environment
pip install pikslide
```

`pikslide --version` prints the version installed.

## Usage

```sh
pikslide diagram.pik diagram.pptx                        # a one-slide deck, sized to the diagram
pikslide diagram.pik diagram.pptx --png                  # and diagram.png, drawn by PowerPoint where there is one
pikslide diagram.pik --template corporate.potx           # on the template's slide, in its theme
pikslide diagram.pik --check                             # lay it out, write nothing: errors, warnings and where each object went, as JSON
pikslide --install-font MyFont.ttf                       # a font this machine lacks, for `fit` and the picture
```

It exits with 0 when it's done, 1 on an error (with `--strict`, on a
stand-in for the deck's theme or fonts too), and 2 on a command line it
can't read.

`--png` (and `--pdf`) use PowerPoint itself, on Windows or from WSL with
a Windows install. Anywhere else, pikslide draws the picture itself,
close to PowerPoint's, except that it never shows text overflowing: the
warnings tell that.

A tool that assembles a deck with python-pptx can instead draw a diagram
onto a slide of its own, with `pikslide.parse()`, `pikslide.layout()` and
`pikslide.render_into()`: see
[spec.md §6](https://github.com/mkyutani/pikslide/blob/main/src/pikslide/docs/spec.md#6-use-from-other-tools).

`pikslide --help` lists every flag and help topic. The language
reference is built in, so neither you nor an LLM needs this repository
to write a diagram: `pikslide --help intro` is the language in one page,
the place to start, and `pikslide --help llm` is all of it in one text,
for an LLM to read once.

The full manuals, the language's design and its grammar, are in this
repository:
[spec.md](https://github.com/mkyutani/pikslide/blob/main/src/pikslide/docs/spec.md)
and
[grammar.md](https://github.com/mkyutani/pikslide/blob/main/src/pikslide/docs/grammar.md).

## In an LLM host: the plugin and the MCP server

For hosts where an LLM doesn't run commands itself, pikslide comes as a
plugin, with a skill that teaches the LLM to draw with it, and as an MCP
server, [pikslide-mcp](https://github.com/mkyutani/pikslide/tree/main/pikslide-mcp).

In Claude Code, install the plugin from this repository:

```
/plugin install pikslide --marketplace mkyutani/pikslide
```

(or, before Claude Code 2.1.275, `/plugin marketplace add mkyutani/pikslide`
and then `/plugin install pikslide@pikslide`). It starts pikslide-mcp,
which needs [uv](https://docs.astral.sh/uv/), in the project's
directory: diagrams are read and written there.

Each [GitHub release](https://github.com/mkyutani/pikslide/releases)
carries `pikslide-plugin-X.Y.Z.zip`, the plugin with pikslide's wheel in
its skill: in a host's sandbox, the skill installs pikslide from it,
needing no network. Any other MCP host runs `uvx pikslide-mcp`.

## Versions

pikslide, pikslide-mcp and the plugin share one version. Before 1.0.0,
a patch release only fixes, and a minor release may change anything:
the language, the command, `--check`'s JSON, the library and
pikslide-mcp's tools. Its notes say what a diagram may find changed.

## Acknowledgments

pikslide descends from Brian Kernighan's `pic` (1984), which placed named
objects one after another instead of at coordinates, and D. Richard Hipp's
[pikchr](https://pikchr.org/), which carried that idea into a modern
language emitting SVG. pikslide's tokenizer, grammar, macro expansion and
layout engine began as a port of pikchr's own, default sizes, placement
and edge geometry included, and its test fixtures under
`tests/fixtures/examples/` are pikchr's example diagrams. pikchr is
released under the Zero-Clause BSD license; see
[NOTICE](https://github.com/mkyutani/pikslide/blob/main/NOTICE).

## License

[0BSD](https://github.com/mkyutani/pikslide/blob/main/LICENSE)
