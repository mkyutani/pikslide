"""Each link in the repository's Markdown to a file of the repository
finds it (#87): a relative link from its page's directory, and an
absolute one to `main` on GitHub, as README and pikslide-mcp's README
give them so that they work on PyPI, from the repository's root. A link's
`#anchor` into a Markdown page names a heading of it, as GitHub makes
them. Links elsewhere are left alone, and so is what is in code."""

from __future__ import annotations

import pathlib
import re
import subprocess
from urllib.parse import unquote

import pytest

ROOT = pathlib.Path(__file__).parent.parent
MARKDOWN_FILES = [
    ROOT / name
    for name in subprocess.run(
        ["git", "ls-files", "*.md"], cwd=ROOT, capture_output=True, text=True, check=True
    ).stdout.splitlines()
]

_FENCE = re.compile(r"^(```|~~~).*?^\1", re.M | re.S)
_CODE = re.compile(r"`[^`\n]*`")
_COMMENT = re.compile(r"<!--.*?-->", re.S)
# [text](target "title"), ![alt](target), [label]: target, <img src="target">
_INLINE = re.compile(r"\]\(\s*<?([^)\s>]*)>?(?:\s+\"[^\"]*\")?\s*\)")
_DEFINITION = re.compile(r"^ {0,3}\[[^\]]+\]:\s*<?([^\s>]+)>?", re.M)
_ATTRIBUTE = re.compile(r"""\b(?:src|href)\s*=\s*["']([^"']*)["']""")
_MAIN = (
    "https://github.com/mkyutani/pikslide/blob/main/",
    "https://github.com/mkyutani/pikslide/tree/main/",
    "https://raw.githubusercontent.com/mkyutani/pikslide/main/",
)
_SCHEME = re.compile(r"^[a-z][a-z0-9+.-]*:", re.I)
_HEADING = re.compile(r"^#{1,6}[ \t]+(.*?)(?:[ \t]+#+)?[ \t]*$", re.M)
_HTML_ANCHOR = re.compile(r"""<a\s+(?:name|id)\s*=\s*["']([^"']+)["']""")


def _prose(text: str) -> str:
    """The text, without its code and comments, where a link is no link."""
    return _CODE.sub("", _COMMENT.sub("", _FENCE.sub("", text)))


def _anchors(page: pathlib.Path) -> set[str]:
    """The anchors GitHub gives the page's headings: lowercased, the
    punctuation dropped and each space a hyphen; a heading's second
    anchor ends in -1, its third in -2. And its <a name> and <a id>."""
    text = _FENCE.sub("", page.read_text(encoding="utf-8"))
    anchors = set(_HTML_ANCHOR.findall(text))
    seen: dict[str, int] = {}
    for heading in _HEADING.findall(text):
        heading = re.sub(r"!?\[([^\]]*)\]\([^)]*\)", r"\1", heading)
        heading = re.sub(r"<[^>]+>", "", heading)
        slug = re.sub(r"[^\w\- ]", "", heading.lower()).replace(" ", "-")
        count = seen.get(slug, 0)
        seen[slug] = count + 1
        anchors.add(f"{slug}-{count}" if count else slug)
    return anchors


def _dead_links(page: pathlib.Path) -> list[str]:
    text = _prose(page.read_text(encoding="utf-8"))
    dead = []
    for link in [*_INLINE.findall(text), *_DEFINITION.findall(text), *_ATTRIBUTE.findall(text)]:
        path, _, anchor = link.partition("#")
        path = unquote(path.partition("?")[0])
        if main := next((p for p in _MAIN if path.startswith(p)), None):
            target = ROOT / path.removeprefix(main)
        elif _SCHEME.match(path):
            continue
        else:
            target = page.parent / path if path else page
        if not target.exists():
            dead.append(f"{link}: no such file")
        elif anchor and target.suffix == ".md" and anchor not in _anchors(target):
            dead.append(f"{link}: no such heading")
    return dead


def test_markdown_files_found():
    assert ROOT / "README.md" in MARKDOWN_FILES


@pytest.mark.parametrize("page", MARKDOWN_FILES, ids=lambda p: str(p.relative_to(ROOT)))
def test_links_find_their_files(page: pathlib.Path):
    dead = _dead_links(page)
    assert not dead, "\n".join(dead)
