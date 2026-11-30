"""Pictures inside a group shape, where Excel draws them (capture ``group_place``).

Both platforms draw a group in its anchor's box whatever its ``a:xfrm`` says, under each anchor
kind, and its children by the linear map from the child extent (``chOff``, ``chExt``) onto that
box: a nested group composes, a child past the extent is drawn past the box, flips mirror the
children, and at 90° the box is turned about its center with the children in it. A zero child
extent is where they part: the Mac draws the children at their own EMU size from the group's
offset, outside the anchor's box; on Windows that size is the box's.

xlio's ``DrawingObject.frame`` and the group's flips and rotation, composed as a consumer draws
them, place each case's blue picture where both platforms draw it.
"""

from __future__ import annotations

from pathlib import Path

import pytest

pytest.importorskip("xlsxwriter")
import io

from capture.group_place import CASES, COLUMNS, files

import xlio

CAPTURES = Path(__file__).with_name("captures")
PLATFORMS = {"mac": CAPTURES / "group_place.tsv", "windows": CAPTURES / "windows/group_place.tsv"}
FIELDS = ("group l", "group t", "group w", "group h", "inner l", "inner t", "inner w", "inner h")


def rows(path: Path) -> dict[str, dict[str, str]]:
    lines = [line.split("\t") for line in path.read_text(encoding="utf-8").splitlines()]
    header = next(line for line in lines if line[0] == "case")
    assert header == COLUMNS
    return {r[0]: dict(zip(header, r, strict=True)) for r in lines[lines.index(header) + 1 :]}


def fractions(row: dict[str, str]) -> tuple[float | None, ...]:
    return tuple(float(row[f]) if row[f] else None for f in FIELDS)


def close(a: tuple[float | None, ...], b: tuple[float | None, ...], within: float) -> bool:
    return all(
        (x is None) == (y is None) and (x is None or abs(x - y) <= within)  # type: ignore[operator]
        for x, y in zip(a, b, strict=True)
    )


@pytest.mark.parametrize("platform", list(PLATFORMS))
def test_a_group_fills_its_anchor_box(platform):
    got = rows(PLATFORMS[platform])
    assert list(got) == list(CASES)
    for case, row in got.items():
        assert row["outcome"] == "drawn", case
        if case == "chExt zero" and platform == "mac":
            continue
        group = fractions(row)[:4]
        two_cell = CASES[case].anchor == "twoCell"
        assert close(group, (0.0 if two_cell else None, 0.0, 1.0, 1.0), 0.01), case


@pytest.mark.parametrize("platform", list(PLATFORMS))
def test_children_take_the_linear_map_onto_the_box(platform):
    got = {case: fractions(row)[4:] for case, row in rows(PLATFORMS[platform]).items()}
    expected = {
        "identity": (0.25, 0.5, 0.5, 0.25),
        "child scale": (0.25, 0.5, 0.5, 0.25),
        "xfrm half": (0.25, 0.5, 0.5, 0.25),
        "child outside": (0.75, 0.25, 0.5, 0.25),  # past the box's right edge, not clipped
        "chExt zero": (
            0.25,
            0.5,
            0.5,
            0.25,
        ),  # of the children's own box (the Mac's is not the anchor's)
        "nested": (0.75, 0.5, 0.25, 0.5),
        "flipH": (0.6, 0.5, 0.3, 0.25),  # 0.1 from the left, mirrored
        "flipV": (0.25, 0.6, 0.5, 0.3),
        "rot 90": (0.7, 0.1, 0.2, 0.3),  # (0.1, 0.1, 0.3, 0.2) of the box turned about its center
        "child hidden": (None, None, None, None),
        "oneCell xfrm half": (0.25, 0.5, 0.5, 0.25),
        "absolute xfrm half": (0.25, 0.5, 0.5, 0.25),
    }
    assert got.keys() == expected.keys()
    for case, want in expected.items():
        assert close(got[case], want, 0.01), (case, got[case])


def test_the_platforms_agree_but_on_a_zero_child_extent():
    mac, windows = (rows(path) for path in PLATFORMS.values())
    for case in CASES:
        same = close(fractions(mac[case]), fractions(windows[case]), 0.01)
        assert same == (case != "chExt zero"), case
    # The Mac draws a zero extent's children at their EMU size (that of the one-cell reference,
    # whose ext is the same EMU), not the anchor's box.
    assert mac["chExt zero"]["red px"].split()[2] == mac["oneCell xfrm half"]["red px"].split()[2]


def _blue(objects: tuple[xlio.DrawingObject, ...], chain=()):
    for item in objects:
        if item.name and item.name.startswith("blue"):
            return item, chain
        found = _blue(item.children, (*chain, item))
        if found is not None:
            return found
    return None


def drawn(group: xlio.DrawingObject, box_px: tuple[int, int]):
    """The blue member's box as fractions of the group's anchor box, composed from xlio's frames
    and flips, and a top-level rotation of 90 degrees (which needs the box's size)."""
    found = _blue(group.children, (group,))
    assert found is not None
    member, chain = found
    if member.hidden:
        return (None, None, None, None)
    if member.frame is None:
        return None
    left, top, width, height = member.frame
    for g in reversed(chain):  # innermost group first
        if g.flip_h:
            left = 1 - left - width
        if g.flip_v:
            top = 1 - top - height
        if g is chain[0]:
            break
        parent = g.frame
        assert parent is not None
        left, top = parent[0] + left * parent[2], parent[1] + top * parent[3]
        width, height = width * parent[2], height * parent[3]
    if group.rotation == 90:
        bw, bh = box_px
        fw, fh = bh, bw  # the box turned about its center
        cx, cy = (left + width / 2 - 0.5) * fw, (top + height / 2 - 0.5) * fh
        x, y = -cy, cx  # clockwise on screen
        w, h = height * fh, width * fw
        return ((x - w / 2) / bw + 0.5, (y - h / 2) / bh + 0.5, w / bw, h / bh)
    assert group.rotation == 0
    return (left, top, width, height)


@pytest.mark.parametrize("platform", list(PLATFORMS))
def test_xlio_places_each_child_as_excel_draws_it(platform):
    got = rows(PLATFORMS[platform])
    for case, data in files().items():
        reference, group = xlio.open(io.BytesIO(data))["Data"].drawing.objects
        assert (reference.kind, group.kind) == ("picture", "group")
        red = [int(n) for n in got[case]["red px"].split()]
        placed = drawn(group, (red[2], red[3]))
        if case == "chExt zero":
            assert placed is None  # not in the anchor's box on the Mac
            continue
        assert close(placed, fractions(got[case])[4:], 0.01), (case, placed)
