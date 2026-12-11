"""``set_pivot_table``: a definition completed; contradictions refused, nothing written."""

from __future__ import annotations

import dataclasses
import io
import re
import zipfile

import pytest
from capture import pivot_options

import xlio
import xlio.edit
from tests.test_pivot_refresh import _refresh
from xlio._pivot import OPTIONS

R1, RC = (pivot_options.FILES / f"{name}.xlsx" for name in ("r1", "rc"))
REGION, PRODUCT, YEAR, AMOUNT = range(4)
KEY = ("Pivot", "PT")


def _table(path=R1) -> xlio.PivotTable:
    with xlio.open(path) as book:
        (table,) = book["Pivot"].pivot_tables
    return table


def _set(definition: xlio.PivotTable, path=R1, refresh=None) -> tuple[xlio.PivotTable, bytes]:
    """The table as written from ``definition``, and its part."""
    out = io.BytesIO()
    with xlio.edit.open(path) as package:
        given = {KEY: refresh or _refresh(path)}
        assert package.book.set_pivot_table(KEY, definition, given)
        package.save_to(out)
    with xlio.open(out) as book:
        (table,) = book["Pivot"].pivot_tables
        return table, book.parts.read(table.part)


def _field(table: xlio.PivotTable, k: int, **changes: object) -> xlio.PivotTable:
    fields = list(table.fields)
    fields[k] = dataclasses.replace(fields[k], **changes)  # type: ignore[arg-type]
    return dataclasses.replace(table, fields=tuple(fields))


def test_the_table_given_back_changes_nothing():
    table = _table()
    with xlio.open(R1) as book:
        stored = book.parts.read(table.part)
    assert _set(table)[1] == stored


@pytest.mark.parametrize(("text", "shown"), [("-", True), ("-", False), (None, False)])
def test_texts_and_merged_labels_read_back(text, shown):
    table = _table()
    assert (table.empty_text, table.show_empty, table.error_text, table.merge_labels) == (
        None, True, None, False)  # fmt: skip
    wanted = dataclasses.replace(table, empty_text=text, show_empty=shown, error_text="",
                                 merge_labels=True)  # fmt: skip
    got, data = _set(wanted)
    assert (got.empty_text, got.show_empty, got.error_text, got.merge_labels) == (
        text, shown, "", True)  # fmt: skip
    back, _ = _set(dataclasses.replace(got, empty_text=None, show_empty=True, error_text=None,
                                       merge_labels=False))  # fmt: skip
    assert (back.empty_text, back.show_empty, back.error_text, back.merge_labels) == (
        None, True, None, False)  # fmt: skip
    assert b'showError="1"' in data


def test_a_data_field_named_by_excel_and_the_values_field_placed():
    """The definition the method's documentation shows: the rest follows from the values."""
    table = _table()
    wanted = dataclasses.replace(
        table, data_fields=(*table.data_fields, xlio.DataField("", AMOUNT, "count"))
    )
    got, _ = _set(wanted, refresh=_refresh(RC))
    assert [d.name for d in got.data_fields] == ["Sum of Amount", "Count of Amount2"]
    assert got.column_fields == (YEAR, -2)


def test_two_names_left_to_excel():
    table = _table()
    wanted = dataclasses.replace(
        table, data_fields=tuple(xlio.DataField("", AMOUNT, f) for f in ("sum", "count"))
    )
    got, _ = _set(wanted, refresh=_refresh(RC))
    assert [d.name for d in got.data_fields] == ["Sum of Amount", "Count of Amount2"]


def test_a_field_on_an_axis_and_in_the_values():
    """Region on the rows and counted, as ``add_pivot_table`` builds it."""
    count = xlio.DataField("", REGION, "count")
    with xlio.open(R1) as book:
        held = book["Pivot"].pivot_tables[0]
    got, part = _set(dataclasses.replace(held, data_fields=(count,)))
    assert [d.name for d in got.data_fields] == ["Count of Region"]
    assert got.row_fields == (REGION, PRODUCT)
    assert (got.fields[REGION].axis, got.fields[REGION].data_field) == ("axisRow", True)
    assert b'<pivotField axis="axisRow" dataField="1"' in part


def test_a_data_field_named_by_excel_beside_a_calculated_one():
    """The calculated field has no values in the records."""
    path = pivot_options.FILES.parent / "pivot_calc_edits" / "field_add_second.before.xlsx"
    held = _table(path)
    calculated = next(k for k, f in enumerate(held.cache.fields) if f.formula is not None)
    unnamed = [dataclasses.replace(d, name="") for d in held.data_fields]
    assert calculated in {d.field for d in unnamed}
    got, _ = _set(dataclasses.replace(held, data_fields=tuple(unnamed)), path)
    assert [d.name for d in got.data_fields] == [
        f"Sum of {held.cache.fields[d.field].name}" for d in held.data_fields]  # fmt: skip


def test_a_data_field_the_file_leaves_without_a_name_keeps_none():
    """Given back as read; changed, it takes the name Excel gives."""
    bare = io.BytesIO()
    with zipfile.ZipFile(R1) as src, zipfile.ZipFile(bare, "w") as dst:
        for info in src.infolist():
            body = src.read(info)
            if "pivotTables/pivotTable" in info.filename and "_rels" not in info.filename:
                body = body.replace(b'<dataField name="Sum of Amount"', b'<dataField name=""')
            dst.writestr(info, body)
    held = _table(bare)
    assert held.data_fields[0].name == ""
    kept, part = _set(dataclasses.replace(held, row_grand_totals=False), bare, _refresh(R1))
    assert kept.data_fields == held.data_fields
    assert b'<dataField name=""' in part
    most = dataclasses.replace(held.data_fields[0], function="max")
    got, _ = _set(dataclasses.replace(held, data_fields=(most,)), bare, _refresh(R1))
    assert got.data_fields[0].name == "Max of Amount"


_SUM = xlio.DataField("Sum of Amount", AMOUNT, "sum")


def _filtered_page(table: xlio.PivotTable) -> xlio.PivotTable:
    """Region on the page fields with a label filter, which Excel takes off there."""
    return dataclasses.replace(
        table, row_fields=(PRODUCT,), page_fields=(xlio.PageField(REGION, None),),
        filters=(xlio.PivotFilter(REGION, "captionBeginsWith", value1="E"),),
    )  # fmt: skip


@pytest.mark.parametrize(
    ("change", "match"),
    [
        (lambda t: dataclasses.replace(t, row_fields=(0, 9)), "the rows names field 9"),
        (lambda t: dataclasses.replace(t, column_fields=(-3,)), "the columns names field -3"),
        (lambda t: dataclasses.replace(t, column_fields=(YEAR, PRODUCT)),
         "'Product' both on the rows and on the columns"),
        (lambda t: dataclasses.replace(t, row_fields=(0, 1, 1)), "'Product' twice on the rows"),
        (lambda t: dataclasses.replace(t, page_fields=(xlio.PageField(REGION, None),)),
         "'Region' both on the rows and on the page fields"),
        (lambda t: dataclasses.replace(t, data_fields=(xlio.DataField("X", 7, "sum"),)),
         "data field 'X' names field 7"),
        (lambda t: dataclasses.replace(t, data_fields=(_SUM, _SUM)), "two data fields named"),
        (lambda t: dataclasses.replace(
            t, data_fields=(dataclasses.replace(_SUM, name="region"),)), "under the name of"),
        (lambda t: dataclasses.replace(t, data_fields=(dataclasses.replace(
            _SUM, show_data_as="difference", base_field=PRODUCT, base_item=40),)),
         "base_item 40"),
        (lambda t: dataclasses.replace(
            t, data_fields=(dataclasses.replace(_SUM, function="median"),)), "by 'median'"),
        (lambda t: _field(t, REGION, axis="axisCol"), "'Region' of axis 'axisCol'"),
        (lambda t: _field(t, REGION, data_field=True), "'Region' with data_field True"),
        (lambda t: _field(t, REGION, caption="Product"), "under the name of 'Product'|'Region'"),
        (lambda t: _field(t, REGION, sort_by=xlio.PivotSortScope(3, ())),
         "sorted by data field 3"),
        (lambda t: dataclasses.replace(t, filters=(
            xlio.PivotFilter(REGION, "valueEqual", value1=1.0, data_field=4),)),
         "'Region', by a data field the table lacks"),
        (lambda t: dataclasses.replace(t, filters=(xlio.PivotFilter(12, "today"),)),
         "field 12, which the pivot cache lacks"),
        (lambda t: dataclasses.replace(t, fields=t.fields[:-1]), "one of other fields"),
        (lambda t: dataclasses.replace(t, cache=dataclasses.replace(
            t.cache, missing_items_limit=-1)), "missing_items_limit of -1"),
        (lambda t: _filtered_page(t), "'Region', which goes to the page fields"),
        (lambda t: _field(t, REGION, sort_by=xlio.PivotSortScope(0, ((PRODUCT, 0),))),
         "'Region' sorted at an item of field 'Product'"),
    ],
)  # fmt: skip
def test_a_definition_that_contradicts_itself_is_refused(change, match):
    """Named, and the package as it was."""
    out = io.BytesIO()
    with xlio.edit.open(R1) as package:
        with pytest.raises(ValueError, match=match):
            package.book.set_pivot_table(KEY, change(_table()), {KEY: _refresh(R1)})
        package.save_to(out)
    with xlio.open(out) as after, xlio.open(R1) as before:
        assert all(after.parts.read(n) == before.parts.read(n) for n in before.parts)


def test_no_such_table():
    with xlio.edit.open(R1) as package, pytest.raises(KeyError):
        package.book.set_pivot_table(("Pivot", "No"), _table(), {KEY: _refresh(R1)})


def test_new_items_in_a_filter_and_the_values_row():
    """``includeNewItemsInFilter`` and the Values row, on and back off, the part as it was."""
    table = _table(RC)
    wanted = _field(table, REGION, include_new_items=True)
    got, part = _set(dataclasses.replace(wanted, show_values_row=True), RC)
    assert got.show_values_row
    assert got.fields[REGION].include_new_items
    assert b'includeNewItemsInFilter="1"' in part
    assert b"{962EF5D1" not in part
    assert b"{747A6164" in part  # the other extension stays
    shown = io.BytesIO()
    with xlio.edit.open(RC) as package:
        wanted = dataclasses.replace(wanted, show_values_row=True)
        package.book.set_pivot_table(KEY, wanted, {KEY: _refresh(RC)})
        package.save_to(shown)
    off = _field(dataclasses.replace(_table(shown), show_values_row=False), REGION,
                 include_new_items=False)  # fmt: skip
    with xlio.open(RC) as book:
        assert _set(off, shown, _refresh(RC))[1] == book.parts.read(table.part)


def test_auto_refresh_turned_on_and_off():
    """An extension of the cache's, which Excel leaves out where it is off."""
    table = _table()
    part = table.cache.part
    data: object = R1
    for on in (True, False):
        with xlio.open(data) as book:
            (held,) = book["Pivot"].pivot_tables
        wanted = dataclasses.replace(held, cache=dataclasses.replace(held.cache, auto_refresh=on))
        out = io.BytesIO()
        with xlio.edit.open(data) as package:
            package.book.set_pivot_table(KEY, wanted, {KEY: _refresh(R1)})
            package.save_to(out)
        with xlio.open(out) as book:
            assert book["Pivot"].pivot_tables[0].cache.auto_refresh is on
            assert (b"{DA1E1B2C" in book.parts.read(part)) is on
        data = out


def test_a_build_shows_the_values_row_and_leaves_auto_refresh_off():
    """The row Excel's refresh gives a table that shows it (capture ``pivot_values_row``)."""
    base = pivot_options.FILES.parent / "pivot_combos" / "nest_values.before.xlsx"
    names = ["Region", "Product"]
    texts = {}
    for shown in (False, True):
        out = io.BytesIO()
        with xlio.edit.open(base) as package:
            refresh = _refresh(base)
            source = _table(base).cache.source
            package.sheet("Pivot").add_pivot_table(
                f"{source.sheet}!{source.ref}", refresh, row=40, column=1, rows=names,
                values=[("Amount", "sum"), ("Amount", "count")], name="New",
                show_values_row=shown, auto_refresh=shown,
            )  # fmt: skip
            package.save_to(out)
        with xlio.open(out) as book:
            (new,) = [t for t in book["Pivot"].pivot_tables if t.name == "New"]
            assert (new.show_values_row, new.cache.auto_refresh) == (shown, shown)
            assert new.location.first_data_row == 1 + shown
            texts[shown] = {(c.row, c.column): c.value for c in book["Pivot"].cells()}
    assert texts[True][40, 2] == "Values"
    assert texts[True][41, 2] == texts[False][40, 2]


@pytest.mark.parametrize("name", sorted(OPTIONS))
def test_an_option_of_the_dialog_set_and_back(name):
    """One attribute each, as ``OPTIONS`` names it; put back, the part is as it was."""
    table = _table()
    attribute, absent = OPTIONS[name]
    was = getattr(table, name)
    got, part = _set(dataclasses.replace(table, **{name: not was}))
    assert getattr(got, name) is not was
    said = re.search(rb'\s%s="(\d)"' % attribute.encode(), part)
    assert (said is None) == (was is not absent)
    changed = io.BytesIO()
    with xlio.edit.open(R1) as package:
        package.book.set_pivot_table(
            KEY, dataclasses.replace(table, **{name: not was}), {KEY: _refresh(R1)})  # fmt: skip
        package.save_to(changed)
    back = dataclasses.replace(_table(changed), **{name: was})
    with xlio.open(R1) as book:
        assert _alike(_set(back, changed, _refresh(R1))[1]) == _alike(book.parts.read(table.part))


def _alike(part: bytes) -> tuple[list[bytes], bytes]:
    """A definition whatever the order of its root's attributes."""
    head = re.search(rb"<pivotTableDefinition\b[^>]*>", part)
    return sorted(re.findall(rb'[\w:]+="[^"]*"', head[0])), part[head.end() :]


def test_the_alternative_text_and_numbers():
    table = _table()
    wanted = {"alt_title": "Sales & more", "alt_text": "By region", "pages_per_line": 2,
              "compact_indent": 4}  # fmt: skip
    got, part = _set(dataclasses.replace(table, **wanted))
    assert (got.alt_title, got.alt_text) == ("Sales & more", "By region")
    assert (got.pages_per_line, got.compact_indent) == (2, 4)
    assert b' indent="3"' in part
    assert b'altText="Sales &amp; more" altTextSummary="By region" hideValuesRow="1"' in part
    for change in ({"pages_per_line": 256}, {"compact_indent": 128}, {"compact_indent": -1}):
        with pytest.raises(ValueError, match=r"a (pages_per_line|compact_indent) of"):
            _set(dataclasses.replace(table, **change))


def test_a_page_break_after_each_item():
    got, part = _set(_field(_table(), REGION, page_break=True))
    assert got.fields[REGION].page_break
    assert part.count(b'insertPageBreak="1"') == 1


def test_the_caches_settings():
    """Every table's on it; without its records, the cache's part names none."""
    cache = _table().cache
    wanted = dataclasses.replace(
        _table(), cache=dataclasses.replace(
            cache, refresh_on_load=True, missing_items_limit=0, save_data=False),
    )  # fmt: skip
    out = io.BytesIO()
    with xlio.edit.open(R1) as package:
        package.book.set_pivot_table(KEY, wanted, {KEY: _refresh(R1)})
        package.save_to(out)
    with xlio.open(out) as book:
        got = book["Pivot"].pivot_tables[0].cache
        assert (got.refresh_on_load, got.missing_items_limit, got.save_data) == (True, 0, False)
        assert list(got.records()) == []
        assert not [n for n in book.parts if "pivotCacheRecords" in n]
        assert b"r:id" not in book.parts.read(got.part)
    again = io.BytesIO()
    with xlio.edit.open(out) as package:  # saved with them again at a refresh
        data = package.read(cache.part).replace(b' saveData="0"', b"")
        package.set(cache.part, data)
        package.sheet("Pivot").refresh_pivot("PT", _refresh(R1))
        package.save_to(again)
    with xlio.open(again) as book, xlio.open(R1) as first:
        assert list(book["Pivot"].pivot_tables[0].cache.records()) == list(
            first["Pivot"].pivot_tables[0].cache.records())  # fmt: skip


BUILT: dict[str, object] = {
    "autofit_columns": False, "preserve_formatting": False, "show_field_headers": False,
    "show_expand_buttons": False, "show_tooltips": False, "classic_layout": True,
    "enable_show_details": False, "sort_field_list": True, "custom_list_sort": False,
    "pages_per_line": 3, "pages_over_then_down": True, "compact_indent": 4,
    "print_expand_buttons": True, "print_titles": True, "repeat_labels_on_pages": False,
    "alt_title": "Sales", "alt_text": "By region",
    "style": xlio.PivotStyleInfo("PivotStyleDark2", False, True, True, False, False),
}  # fmt: skip
CACHES = {"auto_refresh": False, "refresh_on_load": True, "save_data": False,
          "missing_items_limit": 0}  # fmt: skip


def _made(**given) -> tuple[xlio.PivotTable, bytes, list[str]]:
    base = pivot_options.FILES.parent / "pivot_combos" / "nest_values.before.xlsx"
    out = io.BytesIO()
    with xlio.edit.open(base) as package:
        source = _table(base).cache.source
        package.sheet("Pivot").add_pivot_table(
            f"{source.sheet}!{source.ref}", _refresh(base), row=40, column=1,
            rows=["Region", "Product"], values=[("Amount", "sum"), ("Amount", "count")],
            name="New", **given,
        )  # fmt: skip
        package.save_to(out)
    with xlio.open(out) as book:
        (new,) = [t for t in book["Pivot"].pivot_tables if t.name == "New"]
        titles = [n.text for n in book.defined_names if n.name == "_xlnm.Print_Titles"]
        return new, book.parts.read(new.part), titles


@pytest.mark.parametrize("name", [None, *BUILT])
def test_a_table_built_with_an_option_of_the_dialog(name):
    """As the reader names it; a table built without any has each as the dialog makes one."""
    given = {} if name is None else {name: BUILT[name]}
    new, part, titles = _made(**given)
    usual = {k: not v for k, v in BUILT.items() if isinstance(v, bool)} | {
        "pages_per_line": 0, "compact_indent": 1, "alt_title": None, "alt_text": None,
        "style": xlio.PivotStyleInfo("PivotStyleLight16", True, True, False, False, True),
    }  # fmt: skip
    assert {k: getattr(new, k) for k in BUILT} == {**usual, **given}
    assert bool(titles) is (name == "print_titles")
    plain = re.sub(rb'xr:uid="[^"]*"', b"", _made()[1])
    assert (_alike(re.sub(rb'xr:uid="[^"]*"', b"", part)) == _alike(plain)) is (name is None)


def test_a_table_built_with_its_caches_settings():
    new, _, _ = _made(**CACHES)
    assert {k: getattr(new.cache, k) for k in CACHES} == CACHES
    assert new.cache.record_count
    for change in ({"missing_items_limit": -1}, {"pages_per_line": -1}, {"compact_indent": 128}):
        with pytest.raises(ValueError, match=f"a {next(iter(change))} of"):
            _made(**change)
