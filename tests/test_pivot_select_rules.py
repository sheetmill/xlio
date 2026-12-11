"""Rules made and cleared over a pivot table's selected cells, as Excel's dialog does.

Captures ``pivot_conditions_selected_1`` to ``_4``, ``pivot_conditions_made`` and
``pivot_conditions``.
"""

from __future__ import annotations

import io
import re
import zipfile

import pytest
from capture import pivot_conditions as suite
from capture import pivot_conditions_selected as selected
from capture import pivot_conditions_written as written

import xlio
import xlio.edit
from tests.test_pivot_conditions import _moved, _split
from tests.test_pivot_field_moves import _excel, _refresh, _texts, stepped
from tests.test_pivot_refresh import CAPTURES, _rows
from tests.test_pivot_regroup import _regrouped
from xlio._clear import parse_box
from xlio._pivot_conditions import placed, read_conditions
from xlio._pivot_select import laid, shape
from xlio._pivot_write import layout, normal_lines

Rows = list[list[str]]
_PARTS = {n: k for k, names in selected.PARTS.items() for n in names}
_SCALE = xlio.Rule("colorScale", color_scale=xlio.ColorScale(
    [xlio.Cfvo("min"), xlio.Cfvo("max")], [xlio.Color(rgb="FFFF7128"), xlio.Color(rgb="FFFFEF9C")]
))  # fmt: skip
_BOLD = xlio.DifferentialFormat(font=xlio.Font(bold=True, italic=False))
_BY_FORMULA = [
    ("B6:C6", xlio.Rule("expression", formulas=("B6>100",), dxf=_BOLD)),
    ("B10:B12", xlio.Rule("expression", formulas=("B6>100",), dxf=_BOLD)),
    ("C6:C7", xlio.Rule("cellIs", operator="greaterThan", formulas=("100",), dxf=_BOLD)),
]


def _cells(sqref: str) -> frozenset[tuple[int, int]]:
    boxes = [b for r in sqref.split() if (b := parse_box(r)) is not None]
    return frozenset((r, c) for b in boxes for r in range(b[0], b[2] + 1)
                     for c in range(b[1], b[3] + 1))  # fmt: skip


def _state(rows: Rows, sheet: str = "Pivot") -> dict[int, tuple[object, ...]]:
    """Each rule of ``sheet`` by priority: its kind, its table's, its cells, its areas.

    The cells as a set, the areas as the table's part names them.
    """
    records: dict[int, list[str]] = {}
    for row in rows:
        if row[0] == "part" and "pivotTables/" in row[1]:
            for record in re.findall(r"<conditionalFormat\b.*?</conditionalFormat>", row[2]):
                number = re.search(r'priority="(\d+)"', record)
                assert number is not None
                head = record.split(">", 1)[0]
                records[int(number[1])] = [head.replace(number[0], ""), *re.findall(
                    r"<pivotArea\b[^>]*/>|<pivotArea\b.*?</pivotArea>", record)]  # fmt: skip
    out: dict[int, tuple[object, ...]] = {}
    twins: dict[str, frozenset[tuple[int, int]]] = {}
    for _, at, text in (r for r in rows if r[0] == "format"):
        if not at.startswith(f"{sheet}!"):
            continue
        number = re.search(r'priority="(\d+)"', text)
        sqref = re.search(r'sqref="([^"]*)"|<xm:sqref>([^<]*)', text)
        cells = _cells((sqref[1] or sqref[2]) if sqref else "")
        pivot = 'pivot="1"' in text.split(">", 1)[0]
        if number is None:  # a twin
            twins[re.sub(r' id="[^"]*"|<xm:sqref>.*', "", text)] = cells
            continue
        kinds = re.findall(r'cfRule type="(\w+)"', text)
        out[int(number[1])] = (kinds, pivot, cells, records.get(int(number[1])))
    for text, cells in twins.items():  # each twin where its rule is
        assert cells in {s[2] for s in out.values()}, text
    return out


def _with(data: bytes, rules: list[tuple[str, xlio.Rule]], sheet: str = "Pivot") -> bytes:
    out = io.BytesIO()
    with xlio.edit.open(io.BytesIO(data)) as package:
        for cells, rule in rules:
            box = parse_box(cells)
            assert box is not None
            package.sheet(sheet).add_conditional_format([box], rule)
        package.save_to(out)
    return out.getvalue()


def _cleared(data: bytes, cells: str) -> bytes:
    box = parse_box(cells)
    assert box is not None
    out = io.BytesIO()
    with xlio.edit.open(io.BytesIO(data)) as package:
        package.sheet("Pivot").clear_conditional_formats(*box)
        package.save_to(out)
    return out.getvalue()


def _captured(name: str) -> Rows:
    return _rows(CAPTURES / "windows" / f"{selected.SUITE}_{_PARTS[name]}.tsv", name)


@pytest.mark.parametrize("name", list(selected.SELECTED))
def test_rules_over_selected_cells_as_the_dialog_makes_them(name):
    """The table's records, and the sheet's rules, as Excel's dialog leaves them."""
    data = (selected.FILES / f"{name}.xlsx").read_bytes()
    rules = [(c, _SCALE) for c in selected.SELECTED[name].split()] or _BY_FORMULA
    ours = _state(_split(_with(data, rules)))
    assert ours == _state(_captured(name))


@pytest.mark.parametrize("name", list(selected.SELECTED))
def test_the_cells_a_rule_is_for_are_its_areas(name):
    """Every selection of a table's values: the cells told are those its areas are for."""
    data = (selected.FILES / f"{name}.xlsx").read_bytes()
    with xlio.open(io.BytesIO(data)) as book:
        for table in book["Pivot"].pivot_tables:
            g = shape(table)
            assert g is not None
            refresh = normal_lines(table, _refresh_of(table))
            at = layout(table, refresh, False)
            rows, columns = range(len(g.rows)), range(len(g.columns))
            for top in rows:
                for bottom in rows[top:]:
                    for left in columns:
                        for right in columns[left:]:
                            box = (g.first_row + top, g.first_column + left,
                                   g.first_row + bottom, g.first_column + right)  # fmt: skip
                            found = laid(g, [box])
                            if found is None:  # from an item's line without values: not captured
                                assert g.data > 1
                                assert not g.across
                                continue
                            for area, told in found:
                                held = read_conditions(_root(area))
                                (cells,) = placed(table, refresh, at, held).values()
                                assert (box, sorted(cells or ())) == (box, sorted(told))


def _root(area: bytes):
    """A definition holding a rule of priority 1 over ``area``."""
    import xml.etree.ElementTree as ET

    return ET.fromstring(b"<pivotTableDefinition><conditionalFormats>"
                         b'<conditionalFormat priority="1"><pivotAreas count="1">' + area
                         + b"</pivotAreas></conditionalFormat>"
                         b"</conditionalFormats></pivotTableDefinition>")  # fmt: skip


def _refresh_of(table: xlio.PivotTable):
    from tests.test_pivot_refresh import _refresh_of as of

    return of(table, list(table.cache.records()), {})


def test_a_group_with_its_subtotal_tells_the_subtotal_alone():
    """As Excel's dialog makes it (``B6:G8`` in ``columns``): the caller is told so."""
    data = (selected.FILES / "columns.xlsx").read_bytes()
    with xlio.edit.open(io.BytesIO(data)) as package:
        told = package.sheet("Pivot").add_conditional_format([(6, 2, 8, 7)], _SCALE)
        assert told == [(6, 4, 8, 4), (6, 7, 8, 7)]
        assert package.sheet("Pivot").add_conditional_format([(6, 1, 8, 2)], _SCALE) == [
            (6, 1, 8, 2)
        ]  # a label among them: the sheet's own, as given


@pytest.mark.parametrize("case", list(selected.CLEARED))
def test_rules_of_selected_cells_cleared_and_refreshed(case):
    table, cells = selected.CLEARED[case]
    data = _cleared((suite.FILES / f"{table}.xlsx").read_bytes(), cells)
    rows = _excel(case, f"{selected.SUITE}_4")
    assert _state(_split(data)) == _state(rows[1])
    data = stepped(data, rows[2], True)
    assert _state(_split(data)) == _state(rows[2])


def _made(name: str) -> tuple[bytes, dict[int, int]]:
    """The layout's table with the rules of its selections by xlio, and Excel's priorities of them.

    Each rule as Excel made it (read from the table it saved); the others are of a field.
    """
    rules = suite.LAYOUTS[name][1]
    with xlio.open(suite.FILES / f"{name}.xlsx") as book:
        held = {r.priority: r for f in book["Pivot"].conditional_formats for r in f.rules}
    chosen = [(len(rules) - k, cells) for k, (cells, scope, _) in enumerate(rules)
              if scope == "selection"]  # fmt: skip
    data = _with((selected.FILES / f"{name}.xlsx").read_bytes(),
                 [(cells, held[number]) for number, cells in chosen])  # fmt: skip
    return data, {number: len(chosen) - k for k, (number, _) in enumerate(chosen)}


def _same(ours: dict[int, tuple[object, ...]], excel: dict[int, tuple[object, ...]],
          numbers: dict[int, int]) -> None:  # fmt: skip
    """Each of our rules as Excel's of that selection."""
    assert {numbers[k]: v for k, v in excel.items() if k in numbers} == ours


@pytest.mark.parametrize("name", list(suite.LAYOUTS))
def test_rules_made_by_xlio_stay_as_excel_s_through_every_change(name):
    data, numbers = _made(name)
    _same(_state(_split(data)), _state(_rows(CAPTURES / "windows" / f"{suite.SUITE}_made.tsv",
                                             name)), numbers)  # fmt: skip
    base = data
    for case, (layout_name, steps) in suite.CASES.items():
        if layout_name != name:
            continue
        data = base
        for n, step in enumerate(steps, 1):
            rows = _excel(case, suite.SUITE)[n]
            if case == "alone_group":
                data = _regrouped(data, rows, "PT")
            elif case in ("one_moved", "one_moved_sheet"):
                there = "Pivot" if case == "one_moved" else "Next"
                data = _moved(data, (there, 10, 8) if there == "Pivot" else (there, 3, 12))
                ours, excel = _state(_split(data), there), _state(rows, there)
                assert (case, _ranked(ours)) == (case, _ranked(excel))
                continue
            else:
                data = stepped(data, rows, step[-1]["op"] == "refresh_pivot")
            assert (case, n, _ours(data)) == (case, n, _excel_of(rows, numbers))


def _ours(data: bytes) -> dict[int, tuple[object, ...]]:
    return _state(_split(data))


def _excel_of(rows: Rows, numbers: dict[int, int]) -> dict[int, tuple[object, ...]]:
    return {numbers[k]: v for k, v in _state(rows).items() if k in numbers}


def _ranked(rules: dict[int, tuple[object, ...]]) -> list[object]:
    """The rules made over selected cells in their order, as a move numbers them anew.

    Not those of a field, or of a data field's every value (a ``scope``).
    """
    return [v for _, v in sorted(rules.items(), reverse=True)
            if not (v[3] and "scope=" in str(v[3][0]))]  # fmt: skip


def _refreshed(data: bytes, case: str, rules: list[tuple[str, xlio.Rule]], before: bool,
               cleared: str | None = None, saved: bool = False) -> bytes:  # fmt: skip
    """``data`` given ``rules`` (and ``cleared``) and refreshed as the case's first step.

    ``before``: the rules first. ``saved``: each in an edit of its own.
    """
    refresh = _texts(_refresh(data, _excel(case, suite.SUITE)[1]))

    def rule(package: xlio.edit.Package) -> None:
        for cells, made in rules:
            box = parse_box(cells)
            assert box is not None
            package.sheet("Pivot").add_conditional_format([box], made)
        if cleared is not None:
            box = parse_box(cleared)
            assert box is not None
            package.sheet("Pivot").clear_conditional_formats(*box)

    def again(package: xlio.edit.Package) -> None:
        package.sheet("Pivot").refresh_pivot("PT", refresh)

    steps = [rule, again] if before else [again, rule]
    for group in [[s] for s in steps] if saved else [steps]:
        out = io.BytesIO()
        with xlio.edit.open(io.BytesIO(data)) as package:
            for step in group:
                step(package)
            package.save_to(out)
        data = out.getvalue()
    return data


_COMBINED = [("B6:B8", _SCALE), ("C12", _SCALE), ("B9:D9", _BY_FORMULA[2][1]),
             ("B5:D17", _SCALE), ("A5:B6", _SCALE)]  # fmt: skip


@pytest.mark.parametrize("cleared", [None, "B7:C9"])
@pytest.mark.parametrize("before", [True, False], ids=["rules first", "refresh first"])
@pytest.mark.parametrize("case", ["one_grown", "one_shrunk", "one_same"])
def test_rules_and_a_refresh_in_one_edit_as_in_two(case, before, cleared):
    """Rules made or cleared before a refresh, or after it, are where two edits put them."""
    data = (suite.FILES / "one.xlsx").read_bytes()
    one, two = (_state(_split(_refreshed(data, case, _COMBINED, before, cleared, saved)))
                for saved in (False, True))  # fmt: skip
    assert one == two
    assert sum(v[1] for v in one.values()) > 4


def test_a_second_refresh_after_rules_made_since_the_first_is_refused():
    data = (selected.FILES / "one.xlsx").read_bytes()
    refresh = _texts(_refresh(data, _excel("one_grown", suite.SUITE)[1]))
    with xlio.edit.open(io.BytesIO(data)) as package:
        sheet = package.sheet("Pivot")
        sheet.refresh_pivot("PT", refresh)
        sheet.add_conditional_format([(6, 2, 7, 2)], _SCALE)
        with pytest.raises(ValueError, match="'PT' has conditional formats changed since"):
            sheet.refresh_pivot("PT", refresh)


def test_a_table_moved_to_another_sheet_after_its_rules_changed_is_refused():
    data = (selected.FILES / "one.xlsx").read_bytes()
    from tests.test_pivot_moved import _given

    table, refresh = _given(data)
    key = ("Pivot", "PT")
    with xlio.edit.open(io.BytesIO(data)) as package:
        package.sheet("Pivot").add_conditional_format([(6, 2, 7, 2)], _SCALE)
        with pytest.raises(ValueError, match="moved to another sheet after its conditional"):
            package.book.set_pivot_table(key, table, {key: refresh}, cell=("Next", 3, 12))
    with xlio.edit.open(io.BytesIO(data)) as package:  # on its sheet: carried
        package.sheet("Pivot").add_conditional_format([(6, 2, 7, 2)], _SCALE)
        package.book.set_pivot_table(key, table, {key: refresh}, cell=("Pivot", 10, 8))
        out = io.BytesIO()
        package.save_to(out)
    (rule,) = _state(_split(out.getvalue())).values()
    assert rule[1:3] == (True, _cells("I13:I14"))


def _prefixed(data: bytes) -> bytes:
    """``data`` with the sheet ``Pivot``'s part and its pivot table's naming their elements with a
    prefix, as some programs write them."""
    main = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
    with xlio.open(io.BytesIO(data)) as book:
        (table,) = book["Pivot"].pivot_tables
        parts = {book["Pivot"].part, table.part}
    out = io.BytesIO()
    with zipfile.ZipFile(io.BytesIO(data)) as src, zipfile.ZipFile(out, "w") as dst:
        for info in src.infolist():
            part = src.read(info)
            if info.filename in parts:
                text = part.decode().replace(f'xmlns="{main}"', f'xmlns:x="{main}"', 1)
                part = re.sub(r"<(/?)(?![\w.-]+:)(?=\w)", r"<\1x:", text).encode()
                assert b"<x:conditionalFormat" in part
            dst.writestr(info, part)
    return out.getvalue()


def _plain(rows: Rows) -> Rows:
    return [[re.sub(r"<(/?)x:", r"<\1", cell) for cell in row] for row in rows]


@pytest.mark.parametrize("before", [True, False], ids=["rules first", "refresh first"])
def test_parts_whose_elements_carry_a_prefix_take_rules_as_the_others(before):
    data = (suite.FILES / "one.xlsx").read_bytes()
    plain, prefixed = (_state(_plain(_split(_refreshed(d, "one_grown", _COMBINED, before, "B7"))))
                       for d in (data, _prefixed(data)))  # fmt: skip
    assert plain == prefixed
    plain, prefixed = (_state(_plain(_split(_with(d, _COMBINED)))) for d in (data, _prefixed(data)))
    assert plain == prefixed
    assert sum(v[1] for v in plain.values()) == 13


def _added(data: bytes, rules: list[tuple[str, xlio.Rule]], saved: bool) -> bytes:
    """A table like ``one``'s added on the sheet ``Next`` at ``H3``, given ``rules`` there."""
    refresh = _texts(_refresh(data, _excel("one_same", suite.SUITE)[1]))
    names = list(refresh.source)
    source = f"Data!A1:{chr(ord('A') + len(names) - 1)}{len(refresh.source[names[0]]) + 1}"
    out = io.BytesIO()
    with xlio.edit.open(io.BytesIO(data)) as package:
        package.sheet("Next").add_pivot_table(source, refresh, row=3, column=8, name="New",
                                              rows=["Region", "Product"], columns=["Channel"],
                                              values=[("Amount", "sum")])  # fmt: skip
        if saved:
            package.save_to(out)
            return _with(out.getvalue(), rules, "Next")
        for cells, rule in rules:
            box = parse_box(cells)
            assert box is not None
            package.sheet("Next").add_conditional_format([box], rule)
        package.save_to(out)
    return out.getvalue()


def test_rules_over_a_table_added_in_the_same_edit():
    data = (suite.FILES / "one.xlsx").read_bytes()
    rules = [("I5:J7", _SCALE), ("I8:K8", _SCALE), ("H5:I5", _SCALE)]
    one, two = (_state(_split(_added(data, rules, saved)), "Next") for saved in (False, True))
    assert one == two
    assert [v[1] for _, v in sorted(one.items())] == [False, True, True]


_WRITTEN = CAPTURES / "windows" / f"{written.SUITE}.tsv"


def _job(case: str) -> dict[int, Rows]:
    return _excel(case, written.SUITE)


@pytest.mark.skipif(not _WRITTEN.exists(), reason="the Windows job is not read yet")
@pytest.mark.parametrize("case", [*written.SELECTED, *written.CLEARED])
def test_excel_opens_saves_and_refreshes_the_rules_xlio_writes(case):
    """Each opens without a repair, as written, and a refresh puts the rules where xlio's does."""
    data = (written.FILES / f"{case}.xlsx").read_bytes()
    rows = _job(case)
    assert not any(r[0] == "refused" for r in rows[1])
    assert _state(_plain(_split(data))) == _state(rows[1])
    if case == "beside":  # two tables on one cache, refreshed over the same source: their rules
        # as they were (the sheet's own lose the values, as at any refresh)
        assert {k: v for k, v in _state(rows[2]).items() if v[1]} == {
            k: v for k, v in _state(rows[1]).items() if v[1]
        }
        return
    assert _state(_plain(_split(stepped(data, rows[2], True)))) == _state(rows[2])


@pytest.mark.skipif(not _WRITTEN.exists(), reason="the Windows job is not read yet")
@pytest.mark.parametrize("case", list(written.DIALOG))
def test_the_dialog_s_rules_over_the_same_cells_or_two_ranges(case):
    data = (selected.FILES / "one.xlsx").read_bytes()
    out = io.BytesIO()
    with xlio.edit.open(io.BytesIO(data)) as package:
        for cells in written.DIALOG[case]:
            boxes = [parse_box(c) for c in cells.split(",")]
            package.sheet("Pivot").add_conditional_format(boxes, _SCALE)  # type: ignore[arg-type]
        package.save_to(out)
    rows = _job(case)
    assert _state(_split(out.getvalue())) == _state(rows[1])
    assert _state(_split(stepped(out.getvalue(), rows[2], True))) == _state(rows[2])


_ON_THE_MAC = CAPTURES / f"{written.SUITE}.tsv"


@pytest.mark.skipif(not _ON_THE_MAC.exists(), reason="the Mac run is not read yet")
@pytest.mark.parametrize("case", [*written.SELECTED, *written.CLEARED])
def test_excel_for_mac_opens_and_refreshes_the_rules_xlio_writes(case):
    data = (written.FILES / f"{case}.xlsx").read_bytes()
    rows = _rows(_ON_THE_MAC, case)
    assert not any(r[0] == "refused" for r in rows)
    if case == "beside":  # two tables on one cache: their rules as written
        assert {k: v for k, v in _state(rows).items() if v[1]} == {
            k: v for k, v in _state(_plain(_split(data))).items() if v[1]
        }
        return
    assert _state(_plain(_split(stepped(data, rows, True)))) == _state(rows)
