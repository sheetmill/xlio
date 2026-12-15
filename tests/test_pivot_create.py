"""``add_pivot_table`` against the pivot tables Excel makes (``pivot_create``, ``pivot_refresh``).

Capture ``pivot_refresh`` keeps each table Excel for Windows built by the object model
(``tests/files/pivot_refresh/<case>.before.xlsx``): xlio builds the same table on the same base,
its computation read back from Excel's, and writes the same cache definition, records, table
definition and cells, but for what the dialog writes differently (``createdVersion`` 8 and the
cache's ``autoRefresh`` extension: capture ``tests/captures/windows/pivot_create.tsv``, case
``dialog``), the revision ids and the cache's id. Capture ``pivot_build`` gives the tables
Excel builds beside a value and a count's number format.
"""

from __future__ import annotations

import dataclasses
import io
import re
from pathlib import Path

import pytest
from capture import pivot_build, pivot_combos, pivot_functions, pivot_pages, pivot_refresh

import xlio
import xlio.edit
from tests.test_pivot_refresh import FILES, _normal, _refresh

CAPTURE = Path(__file__).parent / "captures" / "windows" / "pivot_create.tsv"


def _capture(case: str) -> dict[str, str]:
    out = {}
    for line in CAPTURE.read_text(encoding="utf-8").splitlines():
        if line.startswith("#") or line.startswith("case\t"):
            continue
        fields = line.split("\t")
        if fields[0] == case:
            out[fields[2]] = fields[3]
    return out


def _plain(rows: list[tuple[str, ...]]) -> list[tuple[str, ...]]:
    """Without revision ids, number formats' text as Excel saves it."""
    out = []
    for row in rows:
        text = re.sub(r'\sxr:uid="\{[^}]*\}"', "", "\t".join(row))
        text = text.replace("yyyy\\-mm\\-dd", "yyyy-mm-dd")  # XlsxWriter's base, as saved
        out.append(tuple(text.split("\t")))
    return out


def _as_the_dialog(rows: list[tuple[str, ...]]) -> list[tuple[str, ...]]:
    """Excel's object-model build as the dialog writes it (case ``dialog``)."""
    dialog = _capture("dialog")["xl/pivotCache/pivotCacheDefinition1.xml"]
    m = re.search(r'<ext uri="\{DA1E1B2C[^"]*".*?</ext>', dialog)
    assert m is not None
    out = []
    for row in rows:
        text = "\t".join(row)
        text = re.sub(r'\bcreatedVersion="6"', 'createdVersion="8"', text)
        text = re.sub(r'(<ext uri="\{F4336242)', lambda g: m[0] + g[1], text)
        out.append(tuple(text.split("\t")))
    return out


def _build(base: Path, case: str, suite=pivot_refresh, **given: object) -> tuple[str, bytes]:
    spec = {**suite.CASES[case], **given.pop("spec", {})}  # type: ignore[dict-item]
    refresh = _refresh(suite.FILES / f"{case}.before.xlsx")
    if spec.get("pages"):  # top first: the job's object model adds each above the last
        given["pages"] = spec["pages"][::-1]
    names = list(refresh.source)
    rows = len(refresh.source[names[0]]) + 1
    source = f"Data!A1:{chr(ord('A') + len(names) - 1)}{rows}"
    out = io.BytesIO()
    with xlio.edit.open(base) as package:
        name = package.sheet("Pivot").add_pivot_table(
            source, refresh, row=3, column=1, rows=spec["rows"], columns=spec["cols"],
            values=spec["values"], **given,
        )  # fmt: skip
        package.save_to(out)
    return name, out.getvalue()


@pytest.fixture(scope="module")
def bases(tmp_path_factory: pytest.TempPathFactory) -> dict[str, Path]:
    pytest.importorskip("xlsxwriter")
    return pivot_refresh.bases(tmp_path_factory.mktemp("bases"))


@pytest.mark.parametrize("case", list(pivot_refresh.CASES))
def test_a_table_as_excel_builds_it(bases, case):
    name, data = _build(bases[case], case, name="PT")
    assert name == "PT"
    # known deviation: A pivot cache field of numbers and dates takes its dates' bounds
    mixed = case == "order"
    excel = _plain(_as_the_dialog(
        _normal(pivot_refresh.records((FILES / f"{case}.before.xlsx").read_bytes()), mixed)
    ))  # fmt: skip
    ours = _plain(_normal(pivot_refresh.records(data), mixed))
    assert [r for r in ours if r[0] == "part"] == [r for r in excel if r[0] == "part"]
    assert [r for r in ours if r[0] == "cell"] == [r for r in excel if r[0] == "cell"]


@pytest.fixture(scope="module")
def built(tmp_path_factory: pytest.TempPathFactory) -> dict[str, Path]:
    pytest.importorskip("xlsxwriter")
    return pivot_build.bases(tmp_path_factory.mktemp("built"))


@pytest.mark.parametrize("case", ["below", "above", "right", "far", "count"])
def test_a_table_beside_a_value_and_a_count(built, case):
    """Fitting columns is off where a value lies below the table's top in its columns."""
    base = pivot_build.CASES[case][0]
    spec = {"values": [("Amount", "count")]} if case == "count" else {}
    _, data = _build(built[case], base, name="PT", spec=spec)
    excel = _plain(_as_the_dialog(_normal([
        line.split("\t")[1:]
        for line in (CAPTURE.parent / "pivot_build.tsv").read_text(encoding="utf-8").splitlines()
        if line.split("\t", 1)[0] == case
    ])))  # fmt: skip
    ours = _plain(_normal(pivot_refresh.records(data)))
    assert [r for r in ours if r[0] == "part"] == [r for r in excel if r[0] == "part"]
    if case != "count":  # the values are the refresh's: sums here
        assert [r for r in ours if r[0] == "cell"] == [r for r in excel if r[0] == "cell"]


def _basic(bases: dict[str, Path], **given: object) -> tuple[bytes, list[str]]:
    refresh = given.pop("refresh", None) or _refresh(FILES / "basic.before.xlsx")
    out = io.BytesIO()
    with xlio.edit.open(bases["basic"]) as package:
        sheet = package.sheet("Pivot")
        names = [
            sheet.add_pivot_table(
                "Data!A1:D9", refresh, row=row, column=1, rows=["Region"],
                columns=["Product"], values=[("Amount", "sum")], **given,
            )
            for row in given.pop("rows_at", (3,))  # type: ignore[attr-defined]
        ]  # fmt: skip
        package.save_to(out)
    return out.getvalue(), names


def test_names_caches_and_parts(bases):
    data, names = _basic(bases, rows_at=(3, 12))
    assert names == ["PivotTable1", "PivotTable2"]
    with xlio.open(io.BytesIO(data)) as book:
        tables = book["Pivot"].pivot_tables
        assert [(t.name, t.cache.id, t.location.ref) for t in tables] == [
            ("PivotTable1", 1, "A3:E8"), ("PivotTable2", 2, "A12:E17"),
        ]  # fmt: skip
        assert tables[0].cache.part != tables[1].cache.part
        assert tables[0].cache.source == xlio.PivotSource("worksheet", "Data", "A1:D9")
        assert [len(list(t.cache.records())) for t in tables] == [8, 8]
    import zipfile

    with zipfile.ZipFile(io.BytesIO(data)) as z:
        types = z.read("[Content_Types].xml").decode()
        assert types.count("pivotCacheDefinition+xml") == 2
        assert types.count("pivotCacheRecords+xml") == 2
        assert types.count("pivotTable+xml") == 2


@pytest.mark.parametrize("pending", [False, True])
@pytest.mark.parametrize("kind", ["table", "name"])
def test_a_source_by_name(bases, kind, pending):
    """The cache names the table or the defined name, as Excel keeps it (capture
    ``pivot_source``), whether the file holds it or this edit makes it."""
    from xlio import TableColumn

    refresh = _refresh(FILES / "basic.before.xlsx")
    spec = {"row": 3, "column": 1, "rows": ["Region"], "columns": ["Product"],
            "values": [("Amount", "sum")]}  # fmt: skip

    def named(package: xlio.edit.Package) -> None:
        if kind == "table":
            columns = [TableColumn(k + 1, n) for k, n in enumerate(refresh.source)]
            package.sheet("Data").add_table(1, 1, 9, 4, columns=columns, name="Sales")
        else:
            package.book.set_name("Src", "Data!$A$1:$D$9")

    def saved(data: bytes, *steps) -> bytes:
        out = io.BytesIO()
        with xlio.edit.open(io.BytesIO(data)) as package:
            for step in steps:
                step(package)
            package.save_to(out)
        return out.getvalue()

    def built(source: str):
        return lambda package: package.sheet("Pivot").add_pivot_table(source, refresh, **spec)

    written = "Sales" if kind == "table" else "Src"
    data = bases["basic"].read_bytes()
    if pending:
        data = saved(data, named, built(written.upper()))
    else:
        data = saved(saved(data, named), built(written.lower()))
    by_range = saved(bases["basic"].read_bytes(), built("Data!A1:D9"))

    def parts(raw: bytes) -> tuple[str, list]:
        book = xlio.open(io.BytesIO(raw))
        (table,) = book["Pivot"].pivot_tables
        text = book.parts.read(table.cache.part).decode()
        source = re.search(r"<worksheetSource[^>]*>", text)
        assert source is not None
        cells = [(c.row, c.column, c.value) for c in book["Pivot"].cells()]
        assert [len(r) for r in table.cache.records()] == [4] * 8
        return source[0], cells

    assert parts(data)[0] == f'<worksheetSource name="{written}"/>'
    assert parts(by_range)[0] == '<worksheetSource ref="A1:D9" sheet="Data"/>'
    assert parts(data)[1] == parts(by_range)[1]


@pytest.mark.parametrize(
    ("source", "message"),
    [("Nothing", "no range with a sheet, table or defined name"), ("One", "one range of the"),
     ("Local", "a name of one sheet"), ("Sum", "one range of the")],
)  # fmt: skip
def test_names_that_are_no_source(bases, source, message):
    refresh = _refresh(FILES / "basic.before.xlsx")
    with xlio.edit.open(bases["basic"]) as package:
        package.book.set_name("One", "Data!$A$1:$D$9,Data!$F$1")
        package.book.set_name("Sum", "SUM(Data!$A$1:$D$9)")
        package.book.set_name("Local", "Data!$A$1:$D$9", sheet="Data")
        with pytest.raises(ValueError, match=message):
            package.sheet("Pivot").add_pivot_table(
                source, refresh, row=3, column=1, rows=["Region"], values=[("Amount", "sum")]
            )


def test_refusals(bases):
    import dataclasses

    refresh = _refresh(FILES / "basic.before.xlsx")
    with xlio.edit.open(bases["basic"]) as package:
        sheet = package.sheet("Pivot")

        def add(source="Data!A1:D9", r=refresh, **given):
            spec = {"row": 3, "column": 1, "rows": ["Region"], "columns": ["Product"],
                    "values": [("Amount", "sum")], **given}  # fmt: skip
            return sheet.add_pivot_table(source, r, **spec)

        with pytest.raises(KeyError):
            add("Nope!A1:D9")
        with pytest.raises(ValueError, match="header row"):
            add("Data!A1:D1")
        with pytest.raises(ValueError, match="4 fields for 3 columns"):
            add("Data!A1:C9")
        with pytest.raises(ValueError, match="no blank one last"):
            add("Data!A1:D10")
        with pytest.raises(ValueError, match="no field 'Nope'"):
            add(rows=["Nope"])
        with pytest.raises(ValueError, match="placed twice"):
            add(columns=["Region"])
        with pytest.raises(ValueError, match="given twice"):
            add(values=[("Amount", "sum"), ("Amount", "sum")])
        with pytest.raises(ValueError, match="summarized by median"):
            add(values=[("Amount", "median")])
        with pytest.raises(ValueError, match="no items for field 'Product'"):
            add(r=dataclasses.replace(refresh, items={"Region": refresh.items["Region"]}))
        with pytest.raises(ValueError, match="one grand total, last"):
            add(r=dataclasses.replace(refresh, row_lines=refresh.row_lines[:-1]))
        with pytest.raises(ValueError, match="name an item field 'Region' lacks"):
            add(
                r=dataclasses.replace(
                    refresh,
                    row_lines=[xlio.PivotLine("data", 0, (9,)), xlio.PivotLine("grand", 0, ())],
                )
            )
        with pytest.raises(ValueError, match="outside the table's lines"):
            add(r=dataclasses.replace(refresh, values={(99, 0, 0): 1}))
        with pytest.raises(ValueError, match="over a value in H20"):
            add(row=18, column=6)
        sheet.set(30, 2, "x")
        with pytest.raises(ValueError, match="over a value in B30"):
            add(row=28)
        assert add(name="Mine") == "Mine"
        with pytest.raises(ValueError, match="holds a pivot table named 'MINE'"):
            add(name="MINE", row=40)
        with pytest.raises(ValueError, match="would cover A3:E8"):
            add(row=5)


@pytest.fixture(scope="module")
def combos(tmp_path_factory: pytest.TempPathFactory) -> dict[str, Path]:
    pytest.importorskip("xlsxwriter")
    folder = tmp_path_factory.mktemp("combos")
    return {**pivot_combos.bases(folder / "c"), **pivot_functions.bases(folder / "f")}


@pytest.mark.parametrize(
    ("suite", "case"),
    [(pivot_combos, c) for c in pivot_combos.CASES]
    + [(pivot_functions, c) for c in pivot_functions.CASES],
)
def test_nested_rows_data_fields_beside_columns_and_functions(combos, suite, case):
    """The tables Excel built in captures ``pivot_combos`` and ``pivot_functions``."""
    _, data = _build(combos[case], case, suite=suite, name="PT")
    before = (suite.FILES / f"{case}.before.xlsx").read_bytes()
    excel = _plain(_as_the_dialog(_normal(pivot_refresh.records(before))))
    ours = _plain(_normal(pivot_refresh.records(data)))
    assert [r for r in ours if r[0] == "part"] == [r for r in excel if r[0] == "part"]
    assert [r for r in ours if r[0] == "cell"] == [r for r in excel if r[0] == "cell"]


def test_data_field_names():
    from xlio._pivot_write import data_field_names

    source = {"V": [1, "x"], "N": [1.5, 2], "D": [None, 1]}
    assert data_field_names([("V", "sum"), ("V", "count")], source) == ["Sum of V", "Count of V"]
    assert data_field_names([("N", "sum"), ("N", "count"), ("N", "sum")], source) == [
        "Sum of N", "Count of N2", "Sum of N2",
    ]  # fmt: skip
    assert data_field_names([("D", "sum")], source) == ["Sum of D"]
    assert data_field_names([("N", "max"), ("N", "min")], source) == ["Max of N", "Min of N"]
    assert data_field_names([("V", "average")], source) == ["Average of V"]


@pytest.fixture(scope="module")
def paged(tmp_path_factory: pytest.TempPathFactory) -> dict[str, Path]:
    pytest.importorskip("xlsxwriter")
    return pivot_pages.bases(tmp_path_factory.mktemp("paged"))


@pytest.mark.parametrize("case", list(pivot_pages.CASES))
def test_page_fields_above_the_table(paged, case):
    """The tables Excel built with page fields at ``Pivot!A3`` (capture ``pivot_pages``): one
    page field above the table there, two moving it down a row."""
    _, data = _build(paged[case], case, suite=pivot_pages, name="PT")
    before = (pivot_pages.FILES / f"{case}.before.xlsx").read_bytes()
    excel = _plain(_as_the_dialog(_normal(pivot_refresh.records(before))))
    ours = _plain(_normal(pivot_refresh.records(data)))
    assert [r for r in ours if r[0] == "part"] == [r for r in excel if r[0] == "part"]
    assert [r for r in ours if r[0] == "cell"] == [r for r in excel if r[0] == "cell"]


def test_settings_that_contradict_the_build(bases):
    refresh = _refresh(FILES / "basic.before.xlsx")
    with xlio.edit.open(bases["basic"]) as package:
        sheet = package.sheet("Pivot")

        def add(**given):
            spec = {"row": 3, "column": 1, "rows": ["Region"], "columns": ["Product"],
                    "values": [("Amount", "sum")], **given}  # fmt: skip
            return sheet.add_pivot_table("Data!A1:D9", refresh, **spec)

        field = xlio.PivotField
        cases = [
            ({"fields": {"Region": field("Region", axis="axisCol")}}, "given on axisCol"),
            ({"fields": {"Units": field("Units", data_field=True)}}, "not in the values"),
            ({"fields": {"Region": field("Product")}}, "name 'Product'"),
            ({"fields": {"Nope": field("Nope")}}, "no field 'Nope'"),
            (
                {"fields": {"Region": field("Region", items=(xlio.PivotItem("data", 0, "x"),))}},
                "items other than the refresh's",
            ),
            (
                {"fields": {"Region": field("Region", subtotals=("default", "sum"))}},
                "automatic subtotals beside functions",
            ),
            (
                {"fields": {"Region": field("Region", sort_by=xlio.PivotSortScope(0))}},
                "without an order",
            ),
            (
                {
                    "fields": {
                        "Region": field(
                            "Region", sort_type="ascending", sort_by=xlio.PivotSortScope(3)
                        )
                    }
                },
                "data field the",
            ),
            ({"values_axis": "rows"}, "beside one data field"),
            (
                {"values": [("Amount", "sum"), ("Units", "sum")], "values_position": 3},
                "values field at 3",
            ),
            ({"form": "classic"}, "in 'classic' form"),
            ({"values": [xlio.DataField("Region", 3)]}, "named as a field"),
            ({"values": [xlio.DataField("A", 9)]}, "field 9, which the cache lacks"),
            ({"row_grand_totals": False}, "row lines need no grand total"),
        ]
        for given, message in cases:
            with pytest.raises(ValueError, match=message):
                add(**given)


def test_a_field_given_by_its_name_alone_changes_nothing(bases):
    """``None`` and the reader's empty defaults mean "not given": the build's own settings."""
    plain, _ = _basic(bases)
    given, _ = _basic(bases, fields={
        "Region": xlio.PivotField("Region"),
        "Amount": xlio.PivotField("Amount", data_field=True),
        "Product": xlio.PivotField("Product", axis="axisCol"),
    })  # fmt: skip
    assert _plain(_normal(pivot_refresh.records(given))) == _plain(
        _normal(pivot_refresh.records(plain))
    )


def test_values_given_as_data_fields(bases):
    """A reader's ``DataField`` builds the data field it reads back as."""
    refresh = _refresh(FILES / "basic.before.xlsx")
    out = io.BytesIO()
    with xlio.edit.open(bases["basic"]) as package:
        package.sheet("Pivot").add_pivot_table(
            "Data!A1:D9", refresh, row=3, column=1, rows=["Region"], columns=["Product"],
            values=[xlio.DataField("Total", 3, "sum", number_format=3)],
        )  # fmt: skip
        package.save_to(out)
    (table,) = xlio.open(io.BytesIO(out.getvalue()))["Pivot"].pivot_tables
    assert table.data_fields == (xlio.DataField("Total", 3, "sum", "normal", 0, 0, 3),)


@pytest.fixture(scope="module")
def optioned(tmp_path_factory: pytest.TempPathFactory) -> dict[str, Path]:
    pytest.importorskip("xlsxwriter")
    from capture import pivot_build_options

    return pivot_build_options.bases(tmp_path_factory.mktemp("optioned"))


def _options_cases() -> list[str]:
    from capture import pivot_build_options

    return list(pivot_build_options.CASES)


@pytest.mark.parametrize("case", _options_cases())
def test_each_setting_as_excel_builds_it(optioned, case):
    """The tables Excel for Windows built with one setting each (capture
    ``pivot_build_options``), built again from the reader's types on the same base: the cache,
    the table and the cells as Excel's."""
    import xml.etree.ElementTree as ET
    import zipfile

    from capture import pivot_build_options

    from tests.test_pivot_build_options import _as_given, _built

    before = (pivot_build_options.FILES / f"{case}.before.xlsx").read_bytes()
    (table,) = xlio.open(io.BytesIO(before))["Pivot"].pivot_tables
    with zipfile.ZipFile(io.BytesIO(before)) as z:
        root = ET.fromstring(z.read(table.part))
    refresh = _as_given(table, _refresh(pivot_build_options.FILES / f"{case}.before.xlsx"))
    data = _built(table, root, refresh, optioned[case])
    excel = _plain(_as_the_dialog(_normal(pivot_refresh.records(before))))
    ours = _plain(_normal(pivot_refresh.records(data)))
    assert [r for r in ours if r[0] == "part"] == [r for r in excel if r[0] == "part"]
    assert [r for r in ours if r[0] == "cell"] == [r for r in excel if r[0] == "cell"]


@pytest.mark.parametrize("case", ["x", "na", "dash", "dashes", "zero", "empty"])
def test_a_text_for_empty_cells_as_excel_builds_it(tmp_path, case):
    """``empty_text``: the tables Excel built with each text (capture ``pivot_null_string``),
    built again from the reader's types: the table and its cells as Excel's."""
    pytest.importorskip("xlsxwriter")  # its base is built with it
    import xml.etree.ElementTree as ET
    import zipfile

    from capture import pivot_null_string

    from tests.test_pivot_build_options import _as_given, _built

    path = pivot_null_string.FILES / f"{case}.before.xlsx"
    before = path.read_bytes()
    (table,) = xlio.open(io.BytesIO(before))["Pivot"].pivot_tables
    with zipfile.ZipFile(io.BytesIO(before)) as z:
        root = ET.fromstring(z.read(table.part))
    shown = {"x": "x", "na": "n/a", "dash": 0, "dashes": "--", "zero": 0, "empty": None}[case]
    refresh = _as_given(table, _refresh(path))
    refresh = dataclasses.replace(refresh, values={
        k: None if v == shown else v for k, v in refresh.values.items()})  # fmt: skip
    base = pivot_null_string.bases(tmp_path)[case]
    data = _built(table, root, refresh, base)
    excel = _plain(_as_the_dialog(_normal(pivot_refresh.records(before))))
    ours = _plain(_normal(pivot_refresh.records(data)))
    assert [r for r in ours if r[0] == "part"] == [r for r in excel if r[0] == "part"]
    assert [r for r in ours if r[0] == "cell"] == [r for r in excel if r[0] == "cell"]
