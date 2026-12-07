"""What the README and the documentation state about the package agrees with the package."""

from __future__ import annotations

import re
from pathlib import Path

import xlio


def test_the_readme_pins_this_minor_version():
    version = re.match(r"(\d+\.\d+)\.", xlio.__version__)
    assert version is not None
    for doc in ("README.md", "docs/index.md"):
        text = (Path(__file__).parents[1] / doc).read_text(encoding="utf-8")
        assert re.findall(r"`xlio==([\d.]+)\.\*`", text) == [version[1]], doc


def _section(text: str, start: str, end: str) -> str:
    at = text.index(start)
    return text[at : text.index(end, at + len(start))].strip()


def test_the_readme_and_the_documentation_cover_the_same():
    """The README (the PyPI page) and ``docs/index.md`` give the same coverage and platforms."""
    root = Path(__file__).parent.parent
    readme = (root / "README.md").read_text(encoding="utf-8")
    index = (root / "docs" / "index.md").read_text(encoding="utf-8")
    assert _section(readme, "## What it covers", "\n## ") == _section(
        index, "## What it covers", "Python 3.11 or later."
    )
    assert _section(readme, "Which Excel it follows", "\n\n") == _section(
        index, "Which Excel it follows", "\n\n"
    )
