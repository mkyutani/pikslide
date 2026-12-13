"""render-png PPTX [PNG]: the deck's first slide as a PNG, drawn by
PowerPoint, as `pikslide --png` draws one; an error when PowerPoint can't
be reached (where `pikslide --png` draws it itself, which this can't).
setup.sh installs it with the venv's Python as its interpreter."""

import sys
from pathlib import Path

from pikslide.render import RenderError, render_deck

USAGE = "usage: render-png PPTX [PNG]: PPTX's first slide as a PNG (default: PPTX's name, .png), drawn by PowerPoint"

args = sys.argv[1:]
if args[:1] in (["-h"], ["--help"]):
    print(USAGE)
    sys.exit(0)
if len(args) not in (1, 2) or any(a.startswith("-") for a in args):
    sys.exit(USAGE)
pptx = args[0]
# A deck that isn't there would reach PowerPoint, and its error read as
# PowerPoint not answering.
if not Path(pptx).is_file():
    sys.exit(f"render-png: no such file: {pptx}")
png = args[1] if len(args) == 2 else str(Path(pptx).with_suffix(".png"))
try:
    render_deck(pptx, png, "png", renderer="powerpoint")
except RenderError as e:
    sys.exit(f"render-png: {e}")
print(f"wrote {png}")
