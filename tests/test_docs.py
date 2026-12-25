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


def test_every_file_the_documentation_includes_ships_in_the_sdist():
    """A page including a project document (``{include} ../QUIRKS.md``) builds from the sdist."""
    import tomllib

    root = Path(__file__).parent.parent
    shipped = tomllib.loads((root / "pyproject.toml").read_text(encoding="utf-8"))
    listed = set(shipped["tool"]["hatch"]["build"]["targets"]["sdist"]["include"])
    included = {
        m[1]
        for page in (root / "docs").glob("*.md")
        for m in re.finditer(r"\{include\}\s+\.\./(\S+)", page.read_text(encoding="utf-8"))
    }
    assert included
    assert included <= listed


def test_what_is_read_by_the_specification_alone_is_marked_and_listed():
    """Each reading no capture confirms has a mark in the source, and a line in the docs."""
    root = Path(__file__).parents[1]
    mark = "# by the specification, not captured: "
    marked = [
        line.partition(mark)[2]
        for path in sorted((root / "src/xlio/_binary").glob("*.py"))
        for line in path.read_text(encoding="utf-8").splitlines()
        if mark in line
    ]
    page = (root / "docs/binary.md").read_text(encoding="utf-8")
    section = page.partition("\n## Read by the specification")[2]
    listed = [x[2:].partition(": ")[0] for x in section.splitlines() if x.startswith("- ")]
    assert sorted(listed) == sorted(marked)
    assert len(set(marked)) == len(marked)
