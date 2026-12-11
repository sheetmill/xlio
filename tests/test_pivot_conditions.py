"""The conditional formats of a pivot table's fields, kept as it changes.

Captures ``pivot_conditions_made``, ``pivot_conditions``, ``pivot_conditions_more`` and
``pivot_conditions_edges``.
"""

from __future__ import annotations

import io
import re

import pytest
from capture import pivot_conditions as suite
from capture import pivot_conditions_edges as edges
from capture import pivot_conditions_more as more

import xlio
import xlio.edit
from tests.test_pivot_field_moves import _compared, _excel, _refresh, _texts, stepped
from tests.test_pivot_moved import _given
from tests.test_pivot_refresh import CAPTURES, _refresh_of, _rows
from tests.test_pivot_regroup import _regrouped
from tests.watchdog import bounded
from xlio._clear import parse_box, ref_of
from xlio._pivot_conditions import _joined, placed, read_conditions
from xlio._pivot_write import layout, normal_lines

Rows = list[list[str]]


def _split(data: bytes) -> Rows:
    return ["\t".join(r).split("\t") for r in suite.records(data)]


def _rules(rows: Rows) -> dict[bool, list[tuple[str, ...]]]:
    """The fields' rules and the sheets' own, each as its sheet, its text and its range.

    The ranges in no order: the one Excel gives two of them follows no rule found.
    """
    out: dict[bool, list[tuple[str, ...]]] = {True: [], False: []}
    for _, at, text in (r for r in rows if r[0] == "format"):
        found = re.search(r'sqref="([^"]*)"|<xm:sqref>([^<]*)', text)
        cells = " ".join(sorted((found[1] or found[2]).split())) if found else "none"
        drawn = r' id="\{[^"]*"|<x14:id>[^<]*| xmlns:xm="[^"]*"|sqref="[^"]*"|<xm:sqref>[^<]*'
        out['pivot="1"' in text.split(">", 1)[0]].append(
            (at.split("!")[0], re.sub(drawn, "", text), cells)
        )
    return out


def _rest(rows: Rows, first: bool) -> list[str]:
    """The parts and the cells.

    Excel turns the list of a table's rules at each save of what it read: after a case's first
    step, they are compared in no order.
    """
    out = _compared([r for r in rows if r[0] != "format"])
    if first:
        return out
    record = r"<conditionalFormat .*?</conditionalFormat>"
    return [re.sub(r"(<conditionalFormats[^>]*>)(.*?)(</conditionalFormats>)",
                   lambda m: m[1] + "".join(sorted(re.findall(record, m[2]))) + m[3], row)
            for row in out]  # fmt: skip


def _same(data: bytes, rows: Rows, n: int) -> None:
    mine = _split(data)
    assert (n, _rules(mine)) == (n, _rules(rows))
    assert (n, _rest(mine, n == 1)) == (n, _rest(rows, n == 1))


_MOVED = {"one_moved", "one_moved_sheet"}


@pytest.mark.parametrize("case", [c for c in suite.CASES if c not in _MOVED])
def test_rules_follow_the_table_as_excel_moves_them(case):
    layout_name, steps = suite.CASES[case]
    data = (suite.FILES / f"{layout_name}.xlsx").read_bytes()
    for n, step in enumerate(steps, 1):
        rows = _excel(case, suite.SUITE)[n]
        if case == "alone_group":
            data = _regrouped(data, rows, "PT")
        else:
            data = stepped(data, rows, step[-1]["op"] == "refresh_pivot")
        _same(data, rows, n)


@pytest.mark.parametrize(
    "case", [f"{name}_{change}" for name in suite.LAYOUTS for change in ("same", "grown")]
)
def test_rules_after_a_refresh_on_the_mac(case):
    rows = _rows(CAPTURES / f"{suite.SUITE}.tsv", case)
    data = (suite.FILES / f"{suite.CASES[case][0]}.xlsx").read_bytes()
    _same(stepped(data, rows, True), rows, 1)


@pytest.mark.parametrize("name", list(suite.LAYOUTS))
def test_the_dialog_s_rules_apply_where_their_areas_say(name):
    data = (suite.FILES / f"{name}.xlsx").read_bytes()
    refresh = _refresh(data, _split(data))
    with xlio.open(io.BytesIO(data)) as book:
        (table,) = book["Pivot"].pivot_tables
        conditions = read_conditions(book.parts.xml(table.part))
        sheet = {r.priority: sorted(f.sqref.split()) for f in book["Pivot"].conditional_formats
                 if f.pivot for r in f.rules}  # fmt: skip
    refresh = normal_lines(table, refresh)
    found = placed(table, refresh, layout(table, refresh, False), conditions)
    assert {k: sorted(map(ref_of, v or ())) for k, v in found.items()} == sheet


def _moved(data: bytes, cell: tuple[str, int, int]) -> bytes:
    table, refresh = _given(data)
    out = io.BytesIO()
    key = ("Pivot", "PT")
    with xlio.edit.open(io.BytesIO(data)) as package:
        package.book.set_pivot_table(key, table, {key: refresh}, cell=cell)
        package.save_to(out)
    return out.getvalue()


def _numbers(data: bytes) -> list[int]:
    """The priorities in the table's part, each of a rule on its sheet."""
    with xlio.open(io.BytesIO(data)) as book:
        ((sheet, table),) = [(s, t) for s in book for t in s.pivot_tables]
        held = [c.priority for c in read_conditions(book.parts.xml(table.part))]
        rules = {r.priority for f in sheet.conditional_formats if f.pivot for r in f.rules}
        assert set(held) >= rules
    return held


@pytest.mark.parametrize(("case", "cell"), [("one_moved", ("Pivot", 10, 8)),
                                            ("one_moved_sheet", ("Next", 3, 12))])  # fmt: skip
def test_rules_move_with_their_table(case, cell):
    data = _moved((suite.FILES / "one.xlsx").read_bytes(), cell)
    rows = _excel(case, suite.SUITE)[1]
    assert _rules(_split(data)) == _rules(rows)
    excel = next(r[2] for r in rows if "pivotTables/" in r[1])
    numbers = re.findall(r'<conditionalFormat\b[^>]*?priority="(\d+)"', excel)
    assert sorted(_numbers(data)) == sorted(map(int, numbers))


def test_rules_moved_come_before_those_of_the_sheet_they_go_to():
    data = (suite.FILES / "one.xlsx").read_bytes()
    with xlio.open(io.BytesIO(data)) as book:
        (own,) = [f.rules[0] for f in book["Pivot"].conditional_formats if f.sqref == "F5:F9"]
    assert own.priority == 1
    data = _with_rule(data, "Next", (2, 1, 5, 1), own)  # a rule of its own
    data = _moved(data, ("Next", 3, 12))
    ours, excel = (
        [(at, re.findall(r'priority="(\d+)"', text), cells)
         for kept in _rules(rows).values() for at, text, cells in kept]
        for rows in (_split(data), _excel("moved_over_rules", more.SUITE)[1])
    )  # fmt: skip
    assert ours == excel


def _with_rule(
    data: bytes, sheet: str, area: tuple[int, int, int, int], rule: xlio.Rule, position="first"
) -> bytes:
    out = io.BytesIO()
    with xlio.edit.open(io.BytesIO(data)) as package:
        package.sheet(sheet).add_conditional_format([area], rule, position=position)
        package.save_to(out)
    return out.getvalue()


_REFRESHED = {"no_missing": (1, 2), "not_kept": (1,), "renamed": (1,), "renamed_other": (1,),
              "filter_chosen": (), "plain": (2,)}  # fmt: skip


@pytest.mark.parametrize("case", list(_REFRESHED))
def test_rules_in_rarer_changes(case):
    data = more._base(case)
    for n in range(1, len(more.CASES[case][2]) + 1):
        rows = _excel(case, more.SUITE)[n]
        if case == "plain" and n == 1:  # a rule laid over the table, by xlio here
            bold = xlio.DifferentialFormat(font=xlio.Font(bold=True))
            data = _with_rule(data, "Pivot", (2, 1, 6, 4), xlio.Rule(
                "cellIs", operator="greaterThan", formulas=("5",), dxf=bold))  # fmt: skip
            continue
        data = stepped(data, rows, n in _REFRESHED[case])
        mine, excel = _rules(_split(data)), _rules(rows)
        if case == "plain":  # its looks are xlio's
            mine, excel = ({k: [(x[0], x[2]) for x in v] for k, v in r.items()}
                           for r in (mine, excel))  # fmt: skip
        assert (n, mine) == (n, excel)


def _cells_of(rows: Rows) -> list[str]:
    return _compared([r for r in rows if r[0] == "cell"])


def _cells(data: bytes) -> list[str]:
    return _cells_of(_split(data))


@pytest.mark.parametrize("platform", ["windows", "mac"])
@pytest.mark.parametrize("name", list(edges.NO_ROOM))
def test_rules_of_a_table_without_room(name, platform):
    """``#SPILL!`` in its one cell, the rules on the first value there, the others nowhere."""
    case = f"room_{name}"
    data, steps = edges._base(case), _excel(case, edges.SUITE)
    first = steps[1] if platform == "windows" else _rows(CAPTURES / f"{edges.SUITE}.tsv", case)
    data = stepped(data, steps[3], True)  # what it would be, with room
    assert _rules(_split(data)) == _rules(first)
    assert _cells(data) == _cells_of(first)
    data = stepped(data, steps[3], True)
    assert _rules(_split(data)) == _rules(steps[2])
    out = io.BytesIO()
    with xlio.edit.open(io.BytesIO(data)) as package:
        package.sheet("Pivot").clear(*edges.NO_ROOM[name])
        package.save_to(out)
    data = stepped(out.getvalue(), steps[3], True)
    assert _rules(_split(data)) == _rules(steps[3])
    assert _cells(data) == _cells_of(steps[3])


def _covered(rows: Rows) -> list[tuple[object, ...]]:
    """Each rule with its sheet, whether it is the table's, its rules' order and its cells.

    Their order, not the priorities: Excel leaves gaps in those of the rules it makes the last.
    """
    out: list[tuple[str, bool, list[str], list[str], list[tuple[int, int]]]] = []
    for pivot, rules in _rules(rows).items():
        for at, text, cells in rules:
            boxes = [b for r in cells.split() if (b := parse_box(r)) is not None]
            held = {(r, c) for b in boxes for r in range(b[0], b[2] + 1)
                    for c in range(b[1], b[3] + 1)}  # fmt: skip
            kinds = re.findall(r'cfRule type="(\w+)"', text)
            out.append((at, pivot, kinds, re.findall(r'priority="(\d+)"', text), sorted(held)))
    ranks = {at: sorted({int(p) for a, _, _, ps, _ in out for p in ps if a == at})
             for at in {o[0] for o in out}}  # fmt: skip
    return sorted(((at, pivot, kinds, [ranks[at].index(int(p)) for p in ps], held)
                   for at, pivot, kinds, ps, held in out), key=repr)  # fmt: skip


def _again(data: bytes, sheet: str) -> bytes:
    """The table refreshed where it is, its source as it was."""
    with xlio.open(io.BytesIO(data)) as book:
        (table,) = book[sheet].pivot_tables
        cells = {(c.row, c.column): c.value for c in book[sheet].cells()}
        refresh = _texts(_refresh_of(table, list(table.cache.records()), cells))
    out = io.BytesIO()
    with xlio.edit.open(io.BytesIO(data)) as package:
        package.sheet(sheet).refresh_pivot("PT", refresh)
        package.save_to(out)
    return out.getvalue()


def _laid(data: bytes, rules: list[edges.Step]) -> bytes:
    """The capture's rules over the sheets' cells, each after the sheet's own."""
    with xlio.open(suite.FILES / "one.xlsx") as book:
        bar = next(r for f in book["Pivot"].conditional_formats for r in f.rules
                   if r.type == "dataBar")  # fmt: skip
    ends = [xlio.Cfvo("min"), xlio.Cfvo("max")]
    colors = [xlio.Color(rgb="FFFF7128"), xlio.Color(rgb="FFFFEF9C")]
    thirds = [xlio.Cfvo("percent", k) for k in ("0", "33", "67")]
    looks = {
        "data_bar": bar, "cell_value": xlio.Rule("cellIs", operator="greaterThan", formulas=("1",)),
        "color_scale": xlio.Rule("colorScale", color_scale=xlio.ColorScale(ends, colors)),
        "icon_set": xlio.Rule("iconSet", icon_set=xlio.IconSet("3Arrows", thirds)),
    }  # fmt: skip
    for step in rules:
        sheet, area = str(step["range"]).split("!")
        box = parse_box(area)
        assert box is not None
        data = _with_rule(data, sheet, box, looks[str(step["type"])], "last")
    return data


_MOVES = [(m, c) for m in (f"{edges.SUITE}_after", edges.SUITE)
          for c in (edges.AFTER if m.endswith("_after") else edges.MOVES)]  # fmt: skip


@pytest.mark.parametrize("case", [c for c in edges.ORDER_CASES if c != "bare"])
def test_the_rules_a_table_lands_on_keep_their_order_or_go_last(case):
    rows = _excel(case, f"{edges.SUITE}_order")
    data = _laid(edges._base(case), edges.ORDER_CASES[case][0])
    assert _covered(_split(data)) == _covered(rows[1])
    assert _covered(_split(_moved(data, ("Pivot", 10, 8)))) == _covered(rows[2])


@pytest.mark.parametrize(("capture", "case"), _MOVES)
def test_rules_partly_on_a_table_that_moves(capture, case):
    after = capture.endswith("_after")
    name, rules, _, to = (edges.AFTER if after else edges.MOVES)[case]
    data, rows = _laid(edges._base(case), rules), _excel(case, capture)
    assert _covered(_split(data)) == _covered(rows[1])
    sheet, place = to.split("!")
    top = parse_box(place)
    assert top is not None
    data = _moved(data, (sheet, top[0] + 2 * (name == "page"), top[1]))
    assert _covered(_split(data)) == _covered(rows[2])
    if after:
        assert _covered(_split(_again(data, sheet))) == _covered(rows[3])


def test_every_rule_goes_with_its_table():
    """Those on no cells too."""
    rows = _excel("cleared", more.SUITE)
    data, out = stepped(more._base("cleared"), rows[1], True), io.BytesIO()
    with xlio.edit.open(io.BytesIO(data)) as package:
        package.sheet("Pivot").remove_pivot_table("PT")
        package.save_to(out)
    assert _rules(_split(out.getvalue())) == _rules(rows[2])


def test_a_rule_added_first_moves_the_table_s_down_with_the_sheet_s():
    data = (suite.FILES / "one.xlsx").read_bytes()
    rule = xlio.Rule("expression", formulas=("TRUE",))
    assert sorted(_numbers(_with_rule(data, "Pivot", (30, 1, 31, 1), rule))) == list(range(5, 14))


@bounded(seconds=60)
def test_a_long_list_of_ranges_is_joined_in_bounded_time():
    apart = " ".join(f"A{2 * k + 1}" for k in range(200_000))
    element = f'<conditionalFormatting sqref="{apart} C3 C1 C2"/>'.encode()
    assert _joined(element) == element.replace(b"C3 C1 C2", b"C1:C3")
