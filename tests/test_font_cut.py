"""How far down a workbook's font list Excel honours fonts (capture ``font_cut``, both platforms).

Each capture holds, for the two workbooks of ``capture/font_cut.py`` (1,100 fonts, alike or all
distinct), the height Excel fits each probed font's row to on opening, and the font name its
object model reports. xlio reads every cell's font as the list's entry; this pins the captures to
the generator and states what they show, for the reading that will follow them.
"""

from __future__ import annotations

from pathlib import Path

from capture.font_cut import COLUMNS, FILES, PROBES

CAPTURES = Path(__file__).with_name("captures")
PLATFORMS = {"mac": CAPTURES / "font_cut.tsv", "windows": CAPTURES / "windows/font_cut.tsv"}


def heights(path: Path) -> dict[tuple[str, int], float]:
    lines = [line.split("\t") for line in path.read_text(encoding="utf-8").splitlines()]
    header = next(line for line in lines if line[0] == "workbook")
    assert header == COLUMNS
    rows = [dict(zip(header, line, strict=True)) for line in lines if line[0] in FILES]
    assert {r["outcome"] for r in rows} == {"opened"}
    assert all(r["font name"] == ("Calibri" if r["font"] == "0" else "Arial") for r in rows)
    return {(r["workbook"], int(r["font"])): float(r["row height"]) for r in rows}


def test_each_capture_holds_every_probe():
    for path in PLATFORMS.values():
        assert sorted(heights(path)) == sorted((w, f) for w in FILES for f in PROBES)


def test_distinct_fonts_past_the_cut_are_fitted_as_the_default():
    """All 1,100 fonts distinct: the Mac fits fonts 0 to 1,000, Windows 0 to 999; later fonts'
    rows are fitted as the default font's, though the object model reports the font as written.
    Alike fonts are fitted at every position."""
    for platform, last in (("mac", 1000), ("windows", 999)):
        h = heights(PLATFORMS[platform])
        default, big = h["distinct", 0], h["distinct", 1]
        assert big > default
        assert {f: h["distinct", f] == big for f in PROBES[1:]} == {
            f: f <= last for f in PROBES[1:]
        }
        assert all(h["same", f] == big for f in PROBES[1:])
