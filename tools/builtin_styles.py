"""Write ``src/xlio/_builtin_styles.py``: Excel's built-in cell styles, from the captures.

    uv run python tools/builtin_styles.py   # writes the module (then: uv run ruff format)

Read from captures ``cell_style_defs`` (the ``office`` cases: one style applied to a workbook
whose Normal font is Calibri 11, the theme's minor font) on both platforms, and for the Mac's
themed styles, which its gallery did not give up to System Events, ``cell_style_more`` (the same
workbook, the style applied by the object model). Per style: its
``builtinId``; its style format's attributes after the ids (the apply flags, as Excel writes
them); its font: ``normal`` (the Normal font's record), ``hyperlink`` (the Normal font underlined,
in theme color 10), or a record with the theme font's name and the scheme it names left to fill
in, at a size per platform (``None`` where a platform's capture lacks the style); its fill, its
border and its number format record, or ``None`` where the style uses the workbook's first.
"""

from __future__ import annotations

import pprint
import re
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
CAPTURES = ROOT / "tests" / "captures"
OUT = ROOT / "src" / "xlio" / "_builtin_styles.py"
_ATTR = re.compile(r'(\w+)="([^"]*)"')


def _load(path: Path) -> dict[str, list[tuple[str, str, str]]]:
    rows: dict[str, list[tuple[str, str, str]]] = {}
    for line in path.read_text(encoding="utf-8").splitlines():
        if line.startswith(("#", "case\t")):
            continue
        case, kind, index, xml = line.split("\t")
        rows.setdefault(case, []).append((kind, index, xml))
    return rows


def _style(rows: list[tuple[str, str, str]]) -> dict[str, object] | None:
    if any(kind == "refused" for kind, _, _ in rows):
        return None
    lists: dict[str, dict[int, str]] = {}
    for _, index, xml in rows:
        if " " in index:
            name, k = index.split(" ")
            lists.setdefault(name, {})[int(k)] = xml
    cell_style = next(x for k, _, x in rows if k == "cellStyle" and 'builtinId="0"' not in x)
    attrs = dict(_ATTR.findall(cell_style))
    xf = lists["cellStyleXfs"][int(attrs["xfId"])]
    xf_attrs = dict(_ATTR.findall(xf))
    flags = [(k, v) for k, v in xf_attrs.items() if k.startswith("apply")]
    normal = lists["fonts"][0]
    font = lists["fonts"][int(xf_attrs["fontId"])]
    size = re.search(r'<sz val="([^"]*)"/>', font)
    if xf_attrs.get("applyFont") == "0":  # the style leaves the font: Normal's is its record
        assert font == normal
        font_kind: object = "normal"
    elif font == normal.replace("<sz", "<u/><sz").replace(
        '<color theme="1"/>', '<color theme="10"/>'
    ):
        font_kind = "hyperlink"
    else:
        scheme = re.search(r'<scheme val="(\w+)"/>', font)
        template = re.sub(r'<sz val="[^"]*"/>', "<sz/>", font)
        template = re.sub(r'<name val="[^"]*"/>', "<name/>", template)
        font_kind = (template, scheme[1] if scheme else "", size[1] if size else "")
    fill = int(xf_attrs["fillId"])
    border = int(xf_attrs["borderId"])
    number = int(xf_attrs["numFmtId"])
    number_record = next(
        (x for x in lists.get("numFmts", {}).values() if f'numFmtId="{number}"' in x), None
    )
    return {
        "builtin_id": int(attrs["builtinId"]),
        "flags": tuple(flags),
        "font": font_kind,
        "fill": lists["fills"][fill] if fill > 1 else None,
        "border": lists["borders"][border] if border > 0 else None,
        "number_format": (number, number_record),
        "alignment": re.search(r"<alignment\b[^>]*/>", xf)[0] if "<alignment" in xf else None,
    }


def data() -> dict[str, dict[str, object]]:
    """Each built-in style's definition, as the module holds it."""
    found: dict[str, dict[str, dict[str, object] | None]] = {}
    for platform, path in (("windows", CAPTURES / "windows" / "cell_style_defs.tsv"),
                           ("mac", CAPTURES / "cell_style_defs.tsv")):  # fmt: skip
        for case, rows in _load(path).items():
            base, _, name = case.partition(" ")
            if base == "office":
                found.setdefault(name, {})[platform] = _style(rows)
    # The Mac's themed styles, which its gallery did not give up to System Events, by the object
    # model (capture cell_style_more, whose six other styles match their gallery cases)
    for case, rows in _load(CAPTURES / "cell_style_more.tsv").items():
        m = re.fullmatch(r"office (.+) object", case)
        if m and found.get(m[1], {}).get("mac") is None:
            found.setdefault(m[1], {})["mac"] = _style(rows)
    styles: dict[str, dict[str, object]] = {}
    for name, by in sorted(found.items()):
        win = by.get("windows")
        assert win is not None, name
        mac = by.get("mac")
        entry = dict(win)
        sizes = {"windows": None, "mac": None}
        if isinstance(win["font"], tuple):
            sizes["windows"] = win["font"][2]
            if mac is not None:
                assert isinstance(mac["font"], tuple)
                assert mac["font"][:2] == win["font"][:2], name
                sizes["mac"] = mac["font"][2]
            entry["font"] = win["font"][:2]
        if mac is not None:
            others = {k: v for k, v in mac.items() if k != "font"}
            assert others == {k: v for k, v in win.items() if k != "font"}, name
        entry["sizes"] = sizes
        entry["mac"] = mac is not None
        styles[name] = entry
    return styles


DOC = """Excel's built-in cell styles, as it adds them to a workbook (generated; do not edit).

Written by ``tools/builtin_styles.py`` from captures ``cell_style_defs`` and ``cell_style_more``
(both platforms; ``tests/test_builtin_styles.py`` checks it holds what the tool derives). A
style's ``font`` is ``normal``, ``hyperlink``, or a record (``<sz/>`` and ``<name/>`` to fill in)
with the theme font it names (``minor``, ``major``); ``sizes`` gives its size per platform,
``None`` where none was captured; ``mac`` says whether Excel for Mac's style was reached and
recorded.
"""


def build() -> str:
    """The module's text."""
    body = pprint.pformat(data(), width=100, sort_dicts=True)
    return (
        f'"""{DOC.rstrip()}\n"""\n\nfrom __future__ import annotations\n\n'
        f"from typing import Any\n\nSTYLES: dict[str, dict[str, Any]] = {body}\n"
    )


def main() -> None:
    """Write the module."""
    OUT.write_text(build(), encoding="utf-8")


if __name__ == "__main__":
    main()
