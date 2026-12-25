"""An ``.xlsb`` read against the ``.xlsx`` Excel saved of the same workbook in the same session.

The twins are ``capture/binary_twins.py``'s: ``tests/files/binary.tar.xz`` with
``binary_twins.tsv``, and those of pivot tables, slicers and timelines,
``tests/files/binary_pivots.tar.xz`` with ``binary_pivots.tsv``; and the same workbooks saved by
Excel for Windows, ``tests/files/windows_twins.tar.xz`` with ``windows/windows_twins.tsv``
(``capture/windows_twins.py``).
"""

from __future__ import annotations

import dataclasses
import hashlib
import re
import xml.etree.ElementTree as ET
import zipfile
from collections.abc import Mapping
from pathlib import Path

import pytest
from capture.archives import folder, label

import xlio
from xlio._binary._records import stored

FILES = folder(Path(__file__).with_name("files") / "binary")
PIVOTS = folder(Path(__file__).with_name("files") / "binary_pivots")
WINDOWS = folder(Path(__file__).with_name("files") / "windows_twins")
CAPTURES = Path(__file__).with_name("captures")
REFUSED = {
    "binary_twins": [],
    "binary_pivots": [
        f"item_{kind}"
        for kind in ("bool", "bool_gone", "error", "blank_gone", "number_gone", "date_gone")
    ],
}
REFUSED["windows_twins"] = REFUSED["binary_pivots"]  # fmt: skip
"""The sources Excel did not open."""
SUITES = {"binary_twins": FILES, "binary_pivots": PIVOTS, "windows_twins": WINDOWS}
# by label: the folder an archive is unpacked in has another name in every process
CASES = sorted(
    (p.with_suffix("") for folder in SUITES.values() for p in folder.glob("*.xlsb")), key=label
)


def sheets(twins) -> list[tuple[xlio.Sheet, xlio.Sheet]]:
    """The sheets of cells, in pairs."""
    pairs = zip(*twins, strict=True)
    return [(a, b) for a, b in pairs if a.kind == "worksheet"]


def rows(suite: str) -> list[list[str]]:
    where = CAPTURES / "windows" if suite.startswith("windows") else CAPTURES
    text = (where / f"{suite}.tsv").read_text(encoding="utf-8")
    lines = [x for x in text.splitlines() if not x.startswith("#")]
    return [x.split("\t") for x in lines[1:]]


_PLACES = {
    "source",
    "font_id",
    "fill_id",
    "border_id",
    "xf_id",
    "part",
    "unparsed",
    "dxf_id",
    "relationship_id",
}


def content(value):
    """What a record says, without the element it was read from or the numbers of what it uses:
    Excel may number the styles of the two files differently."""
    if dataclasses.is_dataclass(value):
        kept = {f.name: getattr(value, f.name) for f in dataclasses.fields(value)}
        kept = {k: v for k, v in kept.items() if not callable(v)}  # what reads a cache's records
        return type(value).__name__, {k: content(v) for k, v in kept.items() if k not in _PLACES}
    if isinstance(value, tuple | list):
        return [content(v) for v in value]
    if isinstance(value, Mapping):
        return {k: content(v) for k, v in value.items()}
    if isinstance(value, ET.Element):
        return flat(value)
    if isinstance(value, str) and re.match(r"\[[^\]]*\.xls[xb]\]", value):
        return re.sub(r"\.xls[xb]\]", "]", value)  # a pivot chart names its own file
    return value


@pytest.fixture(params=CASES, ids=lambda case: f"{case.parent.name}/{case.name}")
def twins(request):
    with (
        xlio.open(request.param.with_suffix(".xlsx")) as xml,
        xlio.open(request.param.with_suffix(".xlsb")) as binary,
    ):
        yield xml, binary


@pytest.mark.parametrize("suite", SUITES)
def test_the_files_are_the_ones_recorded(suite):
    recorded = {file: value for _, kind, file, value in rows(suite) if kind == "file"}
    files = SUITES[suite]
    held = {p.name: hashlib.sha256(p.read_bytes()).hexdigest() for p in files.iterdir()}
    assert held == recorded
    outcomes = {case: value for case, kind, _, value in rows(suite) if kind == "outcome"}
    saved = {c.name: "saved" for c in CASES if c.parent == files}
    assert outcomes == saved | dict.fromkeys(
        REFUSED[suite],
        "open: Open method of Workbooks class failed" if suite == "windows_twins" else "-50",
    )


def test_numbers_are_written_as_excel_writes_them():
    """Every number the .xlsx twins' cells hold, from its value."""
    texts = set()
    for path in FILES.glob("*.xlsx"):
        with zipfile.ZipFile(path) as z:
            for name in z.namelist():
                if re.fullmatch(r"xl/worksheets/sheet\d+\.xml", name):
                    for kind, text in re.findall(
                        r"<c ([^>]*)>(?:<f[^>]*/>|<f[^>]*>[^<]*</f>)?<v>([^<]*)</v>",
                        z.read(name).decode(),
                    ):
                        if ' t="' not in kind:
                            texts.add(text)
    assert len(texts) > 600
    assert {text: stored(float(text), "") for text in texts} == {text: text for text in texts}


def test_the_workbook_is_the_same(twins):
    xml, binary = twins
    assert [(s.name, s.state, s.kind) for s in binary] == [(s.name, s.state, s.kind) for s in xml]
    assert binary.defined_names == xml.defined_names
    assert (binary.date1904, binary.calc) == (xml.date1904, xml.calc)
    assert content(binary.properties) == content(xml.properties)
    assert binary.cell_metadata == xml.cell_metadata


def test_every_cell_is_the_same(twins):
    for a, b in sheets(twins):
        expected, found = ({(c.row, c.column): c for c in s.cells(rich=True)} for s in (a, b))
        assert found.keys() == expected.keys()
        for at, cell in expected.items():
            other = found[at]
            assert repr(other.value) == repr(cell.value), (a.name, at)
            for name in ("type", "formula", "cm", "vm", "phonetic", "rich"):
                assert getattr(other, name) == getattr(cell, name), (a.name, at, name)


def test_every_cell_looks_the_same(twins):
    xml, binary = twins
    for a, b in sheets(twins):
        for one, other in zip(a.cells(), b.cells(), strict=True):
            expected, found = (
                content(w.styles.cell_formats[c.style]) for w, c in ((xml, one), (binary, other))
            )
            assert found == expected, (a.name, one.row, one.column)


def test_the_styles_no_cell_has_are_the_same(twins):
    expected, found = (w.styles for w in twins)
    assert found.number_formats == expected.number_formats
    for name in ("cell_styles", "differential_formats", "table_styles", "indexed_colors",
                 "mru_colors", "slicer_styles", "timeline_styles"):  # fmt: skip
        assert content(getattr(found, name)) == content(getattr(expected, name)), name


def test_the_styles_twins_hold_every_kind_of_style():
    with xlio.open(FILES / "styles.xlsb") as wb:
        look = wb.styles
        assert len({f.pattern for f in look.fills if isinstance(f, xlio.PatternFill)}) == 19
        assert {f.type for f in look.fills if isinstance(f, xlio.GradientFill)} == {
            "linear",
            "path",
        }
        assert len({b.left.style for b in look.borders if b.left}) == 14
        assert len({a.alignment.horizontal for a in look.cell_formats if a.alignment}) >= 8
        colors = [f.color for f in look.fonts if f.color]
        assert any(c.theme is not None and c.tint for c in colors)
        assert any(c.indexed is not None for c in colors)
        assert len(look.cell_styles) == 6
        assert len(look.differential_formats) >= 11
        assert len(look.table_styles.styles) == 4


LAYOUT = ("properties", "views", "format", "columns", "page_setup", "row_breaks", "column_breaks",
          "protection")  # fmt: skip


def test_the_layout_is_the_same(twins):
    xml, binary = twins
    for name in ("views", "protection"):
        assert content(getattr(binary, name)) == content(getattr(xml, name)), name
    for a, b in zip(xml, binary, strict=True):
        for name in LAYOUT:
            assert content(getattr(b, name)) == content(getattr(a, name)), (a.name, name)


def test_every_row_has_the_same_format(twins):
    xml, binary = twins
    for a, b in zip(xml, binary, strict=True):
        # Excel does not say in the .xlsb it saves that a row shows phonetic guides
        rows = {n: dataclasses.replace(r, phonetic=False) for n, r in a.rows.items()}
        filled = {c.row for c in a.cells()} if a.kind == "worksheet" else set()
        rows = {n: r for n, r in rows.items() if r != xlio.RowFormat() or n not in filled}
        assert b.rows.keys() == rows.keys(), a.name
        for number, expected in rows.items():
            found = b.rows[number]
            # Excel for Windows writes 39.950000000000003 where Excel for Mac writes 39.95, and the
            # .xlsb of neither holds a text; the height is the same
            if expected.raw_height and float(expected.raw_height) == float(found.raw_height or 0):
                expected = dataclasses.replace(expected, raw_height=found.raw_height)
            assert dataclasses.replace(found, style=None) == dataclasses.replace(
                expected, style=None
            ), (a.name, number)
            if expected.custom_format:
                looks = [w.styles.cell_formats[x.style] for w, x in ((xml, expected),
                                                                     (binary, found))]  # fmt: skip
                assert content(looks[1]) == content(looks[0]), (a.name, number)


def test_the_rules_and_the_links_are_the_same(twins):
    xml, binary = twins
    for a, b in zip(xml, binary, strict=True):
        for name in ("conditional_formats", "data_validations", "hyperlinks"):
            assert content(getattr(b, name)) == content(getattr(a, name)), (a.name, name)


BESIDE = ("autofilter", "sort_state", "tables", "threaded_comments", "sparkline_groups",
          "legacy_drawing", "background", "charts")  # fmt: skip


def test_what_stands_beside_the_cells_is_the_same(twins):
    xml, binary = twins
    assert binary.external_books == xml.external_books
    assert binary.persons == xml.persons
    for a, b in zip(xml, binary, strict=True):
        for name in BESIDE:
            assert content(getattr(b, name)) == content(getattr(a, name)), (a.name, name)
        # Excel names no note in the .xlsb, and keeps a control's properties in the .xlsx
        expected, found = (
            [content(dataclasses.replace(c, uid=None)) for c in s.comments] for s in (a, b)
        )
        assert found == expected, a.name
        assert not any(c.uid for c in b.comments)
        if a.controls:
            assert b.controls == ()
        else:
            assert content(b.drawing) == content(a.drawing), a.name


PIVOT_PART = re.compile(r"xl/(pivotTables|pivotCache|slicers|slicerCaches|timelines|"
                        r"timelineCaches)/[^/]*\.xml")  # fmt: skip
UID = "{http://schemas.microsoft.com/office/spreadsheetml/20"


def as_written(element):
    """An element without the ids Excel gives an object for merging copies, which nothing shows."""
    kept = {k: v for k, v in element.attrib.items()
            if not k.endswith("}Ignorable")
            and not (k.startswith(UID) and k.endswith("}uid"))}  # fmt: skip
    return element.tag, kept, element.text or "", [as_written(child) for child in element]


def test_every_pivot_table_cache_and_slicer_is_written_as_excel_writes_it(twins):
    """Each element and attribute of the parts, those no reader of xlio's looks at included."""
    xml, binary = twins
    parts = {part for part in xml.parts if PIVOT_PART.fullmatch(part)}
    assert parts == {part for part in binary.parts if PIVOT_PART.fullmatch(part)}
    for part in parts:
        assert as_written(binary.parts.xml(part)) == as_written(xml.parts.xml(part)), part
        assert binary.parts.content_type(part) == xml.parts.content_type(part), part
        expected, found = (
            {(r.id, r.type, r.target) for r in w.parts.relationships(part)} for w in twins
        )
        assert found == expected, part


def test_pivot_tables_slicers_and_timelines_are_the_same(twins):
    xml, binary = twins
    for name in ("slicer_caches", "timeline_caches"):
        assert content(getattr(binary, name)) == content(getattr(xml, name)), name
    for a, b in zip(xml, binary, strict=True):
        for name in ("slicers", "timelines"):
            assert content(getattr(b, name)) == content(getattr(a, name)), (a.name, name)
        # in the order of the sheet's relationships, which differs between the files
        one_sheet, other_sheet = (
            sorted(s.pivot_tables, key=lambda table: table.name) for s in (a, b)
        )
        assert content(other_sheet) == content(one_sheet), a.name
        for one, other in zip(one_sheet, other_sheet, strict=True):
            expected, found = (
                list(map(repr, t.cache.records())) if t.cache else [] for t in (one, other)
            )
            assert found == expected, (a.name, one.name)


def test_what_is_selected_of_a_pivot_table_is_the_same(twins):
    for a, b in sheets(twins):
        expected, found = (
            [as_written(e) for e in w.parts.xml(s.part).iter() if e.tag.endswith("}pivotSelection")]
            for w, s in zip(twins, (a, b), strict=True)
        )
        assert found == expected, a.name


def flat(element):
    kept = {k: v for k, v in element.attrib.items() if not k.endswith("}Ignorable")}
    return element.tag, kept, element.text, [flat(child) for child in element]


def test_the_links_to_other_workbooks_are_the_same(twins):
    xml, binary = twins
    for a, b in zip(xml.external_links, binary.external_links, strict=True):
        assert flat(binary.parts.xml(b)) == flat(xml.parts.xml(a))
        expected, found = (
            [(r.type, r.target, r.external) for r in w.parts.relationships(p)]
            for w, p in ((xml, a), (binary, b))
        )
        assert found == expected


def test_every_part_that_is_xml_in_both_has_its_content_type(twins):
    """Charts, drawings, pictures, VML, persons and threaded comments, as stored."""
    xml, binary = twins
    for part in binary.parts:
        if part in xml.parts and not part.endswith(".rels"):
            assert binary.parts.content_type(part) == xml.parts.content_type(part), part


AS_STORED = ("xl/charts/", "xl/drawings/", "xl/media/", "xl/persons/", "xl/threadedComments/",
             "xl/theme/")  # fmt: skip


def test_charts_drawings_and_pictures_come_through_as_stored(twins):
    xml, binary = twins
    if any(sheet.controls for sheet in xml):
        return  # the .xlsx has two copies of a control's shape, the .xlsb one
    kept = {p for p in xml.parts if p.startswith(AS_STORED) and not p.endswith(".rels")}
    assert kept == {p for p in binary.parts if p.startswith(AS_STORED) and not p.endswith(".rels")}
    for part in kept:  # a pivot chart names its own file
        assert binary.parts.read(part).replace(b".xlsb]", b".xlsx]") == xml.parts.read(part), part
    for a, b in zip(xml, binary, strict=True):
        expected, found = (
            {(r.type, r.target) for r in s.relationships if "/xl" not in r.type} for s in (a, b)
        )
        named = {(t, x) for t, x in expected if t.endswith(("/drawing", "/vmlDrawing", "/image"))}
        assert named <= found, a.name


def test_the_twins_hold_every_kind_of_thing_beside_the_cells():
    held = set()
    for path in FILES.glob("*.xlsb"):
        with xlio.open(path) as wb:
            held |= {"external_books"} if wb.external_books else set()
            for sheet in wb:
                names = (*BESIDE, "comments", "drawing", "hyperlinks", "data_validations")
                held |= {name for name in names if getattr(sheet, name)}
                if sheet.drawing:
                    held |= {o.kind for o in sheet.drawing.objects}
    assert held >= {*BESIDE, "comments", "drawing", "external_books", "chart", "picture", "shape"}


def test_no_folder_of_a_machine_is_in_a_binary_twin():
    """In no part, a record's UTF-16 text and a link's relationships included."""
    home = re.compile(rb"/(?:Users|home|private|var|Volumes)/|file:|[A-Za-z]:\\\\", re.IGNORECASE)
    for path in (*FILES.iterdir(), *PIVOTS.iterdir(), *WINDOWS.iterdir()):
        with zipfile.ZipFile(path) as z:
            for name in z.namelist():
                data = z.read(name)
                texts = [data] if not name.endswith(".bin") else [data[0::2], data[1::2], data]
                assert not any(home.search(t) for t in texts), (path.name, name)


def test_protected_ranges_are_listed_alike():
    with (
        xlio.open(FILES / "protection.xlsx") as xml,
        xlio.open(FILES / "protection.xlsb") as binary,
    ):
        for name, count in (("Ranges", 3), ("Ranges alone", 1)):
            expected, found = (
                [[dict(r.attrib) for r in u.element] for u in wb[name].unparsed]
                for wb in (xml, binary)
            )
            assert found == expected
            assert [len(ranges) for ranges in found] == [count]


def test_the_merged_ranges_are_the_same(twins):
    xml, binary = twins
    assert [s.merges for s in binary] == [s.merges for s in xml]
    assert [s.dimension for s in binary] == [s.dimension for s in xml]


def test_the_formula_cells_alone_are_the_same(twins):
    for a, b in sheets(twins):
        assert list(b.formulas()) == list(a.formulas())


def test_what_is_not_modeled_is_listed_alike(twins):
    """But for the revision's number and the folder an .xlsx was saved in."""
    expected, found = (
        sorted(
            u.path
            for held in (w, w.styles, *w, *w.slicer_caches, *w.timeline_caches, *tables, *caches)
            for u in held.unparsed
            if u.path not in ("workbook/revisionPtr", "workbook/AlternateContent")
        )
        for w in twins
        for tables in [[t for s in w for t in s.pivot_tables]]
        for caches in [[t.cache for t in tables if t.cache]]
    )
    assert found == expected


def test_nothing_in_the_binary_twin_is_unknown(twins):
    _, binary = twins
    listed = [*binary.unparsed, *binary.styles.unparsed]
    for sheet in binary:
        listed += sheet.unparsed
    paths = {u.path.rpartition("/")[2] for u in listed}
    assert not paths & {"record", "f", "definedName"}
