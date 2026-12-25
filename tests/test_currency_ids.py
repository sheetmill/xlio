"""The code beside a currency format's id, against what Excel saves (``currency_ids``).

The captures, on both platforms: workbooks whose cells use ids 5 to 8 and 41 to 44 with en-US's
codes, Germany's, or none, opened under one of the two regions, two amounts typed, and saved. The
same amounts go in through ``xlio.edit`` with the region's codes given as ``builtin_formats``.
"""

from __future__ import annotations

import io
import re
import zipfile
from pathlib import Path

import pytest

import xlio
import xlio.edit

pytest.importorskip("xlsxwriter")  # the capture modules build their bases with it
from capture.currency_ids import DOLLAR, EURO, SOURCES, TYPED, saved, source

from tests.test_region import settings, unescape

CAPTURES = Path(__file__).parent / "captures"
CODES = {"de": EURO, "en": None}
STYLES = "xl/styles.xml"
TABLE = "xl/pivotTables/pivotTable1.xml"


def rows(platform: str, region: str) -> list[dict[str, str]]:
    folder = CAPTURES if platform == "mac" else CAPTURES / "windows"
    text = (folder / f"currency_ids_{region}.tsv").read_text(encoding="utf-8")
    lines = [x.split("\t") for x in text.split("\n") if x and not x.startswith("#")]
    return [dict(zip(lines[0], x, strict=True)) for x in lines[1:]]


def entered(data: bytes, texts: dict[str, str], region: str, codes: object = None) -> bytes:
    """``data`` with each text typed into its cell under ``region``."""
    out = io.BytesIO()
    given = CODES[region] if codes is None else codes
    with xlio.edit.open(io.BytesIO(data), builtin_formats=given) as package:
        sheet = package.sheet("Sheet1")
        for ref, text in texts.items():
            got = xlio.convert_text(text, regional_settings=settings(region))
            row, column = int(ref[1:]), ord(ref[0]) - 64
            change = xlio.edit.Change(number_format=got.number_format)
            sheet.set(row, column, got.value)
            sheet.set_style(row, column, package.styles.cell_format(0, change))
        package.save_to(out)
    xlio.check(io.BytesIO(out.getvalue()))
    return out.getvalue()


def part(data: bytes, name: str) -> str:
    with zipfile.ZipFile(io.BytesIO(data)) as z:
        return z.read(name).decode() if name in z.namelist() else ""


def with_part(data: bytes, name: str, text: str) -> bytes:
    out = io.BytesIO()
    with zipfile.ZipFile(io.BytesIO(data)) as src, zipfile.ZipFile(out, "w") as dst:
        for held in src.namelist():
            dst.writestr(held, text.encode() if held == name else src.read(held))
    return out.getvalue()


@pytest.mark.parametrize("name", SOURCES)
@pytest.mark.parametrize("region", ["de", "en"])
@pytest.mark.parametrize("platform", ["windows", "mac"])
def test_amounts_and_the_cells_beside_them_are_as_excel_saves_them(platform, region, name):
    typed = dict(zip(("C1", "C2"), TYPED[region], strict=True))
    made = saved(entered(source(SOURCES[name]), typed, region))
    found = [r for r in rows(platform, region) if r["source"] == name]
    assert len(found) == 10
    for row in found:
        number, code = made[row["cell"]]
        theirs = unescape(row["saved_code"])
        if row["cell"][0] == "C":
            assert (number, code) == (row["saved_id"], theirs)
            continue
        assert row["shown_after"] == row["shown_before"]
        if name != "bare" or number in ("6", "8"):  # an id without a code stays so, not needed
            assert code == theirs, row["cell"]


def test_only_the_ids_an_edit_needs_make_way():
    """Excel moves every such code as it opens the file; the others here stay as stored."""
    made = saved(entered(source(DOLLAR), {"C1": "5 €"}, "de"))
    assert made["A2"] == ("164", DOLLAR[6])
    assert made["A1"] == ("5", DOLLAR[5])


def test_a_second_amount_finds_the_way_made():
    once = entered(source(DOLLAR), {"C1": "5 €"}, "de")
    twice = entered(once, {"C3": "6 €"}, "de")
    assert saved(twice) == saved(once) | {"C3": ("6", EURO[6])}
    back = saved(entered(twice, {"C4": "$5"}, "en"))
    assert back["A2"] == back["C4"] or back["A2"][1] == back["C4"][1] == DOLLAR[6]
    assert back["C1"] == back["C3"]
    assert back["C1"][1] == EURO[6]


def test_nothing_moves_without_an_amount():
    data = source(EURO)
    out = io.BytesIO()
    with xlio.edit.open(io.BytesIO(data)) as package:
        package.sheet("Sheet1").set(1, 3, 1.0)
        assert package.styles.cell_format(0, xlio.edit.Change(bold=True)) == 9
        package.save_to(out)
    assert {k: v for k, v in saved(out.getvalue()).items() if k != "C1"} == saved(data)


def test_a_cell_style_keeps_its_look_too():
    styles = part(source(DOLLAR), STYLES)
    own = '<xf numFmtId="6" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>'
    styles = styles.replace('<cellStyleXfs count="1">', '<cellStyleXfs count="2">')
    data = with_part(source(DOLLAR), STYLES, styles.replace("</cellStyleXfs>", own))
    with xlio.open(io.BytesIO(entered(data, {"C1": "5 €"}, "de"))) as wb:
        assert wb.styles.cell_style_formats[1].number_format == DOLLAR[6]


def test_a_pivot_table_names_the_id_its_code_took():
    files = Path(__file__).with_name("files")
    books = (p.read_bytes() for p in sorted(files.rglob("*.xlsx")))
    data = next(b for b in books if "<dataField " in part(b, TABLE))
    table = re.sub(r'(<dataField [^>]*?) numFmtId="\d+"', r"\1", part(data, TABLE))
    data = with_part(data, TABLE, table.replace("<dataField ", '<dataField numFmtId="6" '))
    styles = re.sub(r"<numFmts.*?</numFmts>", "", part(data, STYLES), flags=re.S)
    code = DOLLAR[6].replace('"', "&quot;")
    own = f'<numFmts count="1"><numFmt numFmtId="6" formatCode="{code}"/></numFmts><fonts'
    data = with_part(data, STYLES, styles.replace("<fonts", own, 1))
    out = io.BytesIO()
    with xlio.edit.open(io.BytesIO(data), builtin_formats=EURO) as package:
        package.styles.cell_format(0, xlio.edit.Change(number_format=6))
        package.save_to(out)
    made = part(out.getvalue(), TABLE)
    assert set(re.findall(r'<dataField [^>]*?numFmtId="(\d+)"', made)) == {"164"}


def test_patch_makes_way_as_well(tmp_path):
    base, out = tmp_path / "base.xlsx", tmp_path / "out.xlsx"
    base.write_bytes(source(EURO))
    edit = xlio.CellEdit(None, 5.0, number_format=6)
    xlio.patch(base, out, cells={"Sheet1": {(1, 3): edit}})
    made = saved(out.read_bytes())
    assert made["C1"] == ("6", DOLLAR[6])
    assert made["A2"] == ("164", EURO[6])


@pytest.mark.parametrize(
    ("given", "error", "message"),
    [
        ({9: "0%"}, ValueError, "takes the ids 5, 6, 7, 8, 41, 42, 43, 44.*: 9"),
        ({"6": "0"}, ValueError, "takes the ids"),
        ({True: "0"}, ValueError, "takes the ids"),
        ({6: ""}, ValueError, r"builtin_formats\[6\] is empty"),
        ({6: None}, TypeError, r"builtin_formats\[6\] must be a text"),
        ([6], TypeError, "must be a mapping"),
    ],
)
def test_what_is_refused(given, error, message):
    opened = xlio.edit.open(io.BytesIO(source(None)), builtin_formats=given)
    with pytest.raises(error, match=message):
        opened.__enter__()


def test_an_id_not_given_has_en_us_s_code():
    made = saved(entered(source(None), {"C1": "5 €", "C2": "1,50 €"}, "de", {6: EURO[6]}))
    assert made["C1"] == ("6", EURO[6])
    assert made["C2"] == ("8", DOLLAR[8])


SHOWN = {
    5: "#,##0 €;-#,##0 €", 6: "#,##0 €;[Red]-#,##0 €", 7: "#,##0.00 €;-#,##0.00 €",
    8: "#,##0.00 €;[Red]-#,##0.00 €", 41: '_-* #,##0_-;-* #,##0_-;_-* "-"_-;_-@_-',
    42: '_-* #,##0 €_-;-* #,##0 €_-;_-* "-" €_-;_-@_-',
    43: '_-* #,##0.00_-;-* #,##0.00_-;_-* "-"??_-;_-@_-',
    44: '_-* #,##0.00 €_-;-* #,##0.00 €_-;_-* "-"?? €_-;_-@_-',
}  # fmt: skip
"""Germany's codes as Excel shows them, and as xlformat gives them."""


@pytest.mark.parametrize("number", SHOWN)
def test_a_code_as_excel_shows_it_is_written_as_excel_stores_it(number):
    out = io.BytesIO()
    with xlio.edit.open(io.BytesIO(source(None)), builtin_formats=SHOWN) as package:
        change = xlio.edit.Change(number_format=number)
        package.sheet("Sheet1").set(1, 3, 1.0)
        package.sheet("Sheet1").set_style(1, 3, package.styles.cell_format(0, change))
        package.save_to(out)
    assert saved(out.getvalue())["C1"] == (str(number), EURO[number])


def test_one_code_in_two_spellings_needs_no_way():
    made = saved(entered(source(EURO), {"C1": "5 €"}, "de", SHOWN))
    assert {k: v for k, v in made.items() if k != "C1"} == saved(source(EURO))
    data = source({6: "$#,##0_);[Red]($#,##0)"})
    assert saved(entered(data, {"C1": "$5"}, "en"))["A2"][0] == "6"


def test_the_mapping_is_read_once():
    given = {6: EURO[6]}
    with xlio.edit.open(io.BytesIO(source(None)), builtin_formats=given) as package:
        given[6] = "0"
        assert package.styles.number_format_id(EURO[6]) == 6
