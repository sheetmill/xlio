"""Hyperlinks, tables and data validation added through ``xlio.edit.Sheet``, and read back.

The elements each writer makes equal Excel's saved forms in ``test_links``, ``test_table_write``
and ``test_validation`` (captures ``add_parts`` and ``note_anchor``); these tests take the
public methods: what they refuse, how they combine on one sheet, and what the reader gives back.
"""

from __future__ import annotations

import re
import zipfile
from pathlib import Path

import pytest

pytest.importorskip("xlsxwriter")
from capture import note_anchor

import xlio
import xlio.edit
from xlio import DataValidation, Hyperlink, TableColumn

EXTERNAL = Hyperlink(target="https://example.com/a", display="https://example.com/a")


def _base(tmp_path: Path) -> Path:
    base = tmp_path / "plain.xlsx"
    note_anchor._plain(base)
    return base


def _sheet_xml(path: Path) -> str:
    with zipfile.ZipFile(path) as z:
        return z.read("xl/worksheets/sheet1.xml").decode()


def _columns(*names: str) -> list[TableColumn]:
    return [TableColumn(k, name) for k, name in enumerate(names, 1)]


def test_a_link_is_set_and_read_back(tmp_path):
    base, out = _base(tmp_path), tmp_path / "out.xlsx"
    with xlio.edit.open(base) as package:
        sheet = package.sheet("Data")
        sheet.set_hyperlink(1, 1, 1, 1, EXTERNAL)
        sheet.set_hyperlink(2, 1, 3, 2, Hyperlink(location="Data!A1", tooltip="back"))
        package.save(out)
    with xlio.open(out) as wb:
        links = wb["Data"].hyperlinks
    assert [(h.ref, h.target, h.location, h.tooltip, h.display) for h in links] == [
        ("A1", "https://example.com/a", None, None, "https://example.com/a"),
        ("A2:B3", None, "Data!A1", "back", None),
    ]


def test_a_link_cleared_later_in_the_edit_goes(tmp_path):
    base, out = _base(tmp_path), tmp_path / "out.xlsx"
    with xlio.edit.open(base) as package:
        sheet = package.sheet("Data")
        sheet.set_hyperlink(1, 1, 1, 1, EXTERNAL)
        sheet.clear_hyperlinks(1, 1, 1, 1)
        package.save(out)
    with xlio.open(out) as wb:
        assert wb["Data"].hyperlinks == ()
    with zipfile.ZipFile(out) as z:
        assert not any("hyperlink" in z.read(n).decode() for n in z.namelist() if ".rels" in n)


def test_a_link_set_after_a_clear_replaces_the_stored_one(tmp_path):
    base, first, out = _base(tmp_path), tmp_path / "first.xlsx", tmp_path / "out.xlsx"
    with xlio.edit.open(base) as package:
        package.sheet("Data").set_hyperlink(1, 1, 1, 1, EXTERNAL)
        package.save(first)
    with xlio.edit.open(first) as package:
        sheet = package.sheet("Data")
        sheet.clear_hyperlinks(1, 1, 1, 1)
        sheet.set_hyperlink(1, 1, 1, 1, Hyperlink(target="https://example.com/b"))
        package.save(out)
    with xlio.open(out) as wb:
        assert [h.target for h in wb["Data"].hyperlinks] == ["https://example.com/b"]
    with zipfile.ZipFile(out) as z:
        rels = z.read("xl/worksheets/_rels/sheet1.xml.rels").decode()
    assert "example.com/a" not in rels


@pytest.mark.parametrize(
    "link", [Hyperlink(), Hyperlink(target="https://example.com", location="A1")]
)
def test_a_link_needs_a_target_or_a_location(tmp_path, link):
    with xlio.edit.open(_base(tmp_path)) as package, pytest.raises(ValueError, match="target"):
        package.sheet("Data").set_hyperlink(1, 1, 1, 1, link)


def test_a_range_off_the_grid_is_refused(tmp_path):
    with xlio.edit.open(_base(tmp_path)) as package:
        sheet = package.sheet("Data")
        with pytest.raises(ValueError, match="not a range"):
            sheet.set_hyperlink(0, 1, 1, 1, EXTERNAL)
        with pytest.raises(ValueError, match="not a range"):
            sheet.add_data_validation([(1, 1, 1, 16_385)], DataValidation("whole", formula1="1"))
        with pytest.raises(ValueError, match="range"):
            sheet.add_data_validation([], DataValidation("whole", formula1="1"))
        with pytest.raises(ValueError, match="type"):
            sheet.add_data_validation([(1, 1, 1, 1)], DataValidation(None))


def test_tables_are_named_in_turn_across_sheets(tmp_path):
    base, out = tmp_path / "two.xlsx", tmp_path / "out.xlsx"
    import xlsxwriter  # type: ignore[import-untyped]

    wb = xlsxwriter.Workbook(str(base))
    for name in ("Data", "More"):
        ws = wb.add_worksheet(name)
        ws.write_row(0, 0, ["Name", "Count"])
        ws.write_row(1, 0, ["a", 1])
    wb.define_name("Table2", "=Data!$A$1")
    wb.close()
    with xlio.edit.open(base) as package:
        assert package.sheet("Data").add_table(1, 1, 2, 2, columns=_columns("Name", "Count")) == (
            "Table1"
        )
        more = package.sheet("More")
        assert more.add_table(1, 1, 2, 2, columns=_columns("Name", "Count")) == "Table3"
        with pytest.raises(ValueError, match="holds"):
            more.add_table(4, 1, 5, 2, columns=_columns("A", "B"), name="table1")
        with pytest.raises(ValueError, match="one column per column"):
            more.add_table(4, 1, 5, 2, columns=_columns("A"))
        with pytest.raises(ValueError, match="differ"):
            more.add_table(4, 1, 5, 2, columns=_columns("A", "a"))
        package.save(out)
    with xlio.open(out) as wb:
        tables = [(t.name, t.id, t.ref) for s in wb.sheets for t in s.tables]
        styles = {t.style for s in wb.sheets for t in s.tables}
    assert tables == [("Table1", 1, "A1:B2"), ("Table3", 2, "A1:B2")]
    # XlsxWriter's workbooks name TableStyleMedium9 their default, which Excel takes too
    # (capture table_ui and tests/captures/windows/add_ops.tsv).
    assert styles == {xlio.TableStyleInfo("TableStyleMedium9", False, False, True, False)}


def test_a_table_over_a_merge_is_refused_at_the_save(tmp_path):
    base = tmp_path / "merged.xlsx"
    import xlsxwriter

    wb = xlsxwriter.Workbook(str(base))
    wb.add_worksheet("Data").merge_range(2, 0, 2, 1, "m")
    wb.close()
    with xlio.edit.open(base) as package:
        package.sheet("Data").add_table(1, 1, 3, 2, columns=_columns("A", "B"))
        with pytest.raises(ValueError, match="overlaps"):
            package.save(tmp_path / "out.xlsx")


VALIDATIONS = [
    ([(1, 1, 5, 1)], DataValidation("list", formula1='"Open,Closed"')),
    ([(1, 2, 5, 2), (8, 2, 9, 3)], DataValidation("whole", "between", "0", "10",
                                                 error_style="warning", prompt="0 to 10")),
    ([(1, 4, 5, 4)], DataValidation("list", formula1="Lists!$A$1:$A$2", extension=True)),
]  # fmt: skip


def _fields(v: DataValidation) -> tuple[object, ...]:
    return (v.type, v.operator, v.formula1, v.formula2, v.allow_blank, v.show_drop_down,
            v.show_input_message, v.show_error_message, v.error_style, v.prompt, v.sqref,
            v.extension)  # fmt: skip


def test_validation_is_added_and_read_back(tmp_path):
    base, out = _base(tmp_path), tmp_path / "out.xlsx"
    with xlio.edit.open(base) as package:
        sheet = package.sheet("Data")
        for areas, rule in VALIDATIONS:
            sheet.add_data_validation(areas, rule)
        package.save(out)
    with xlio.open(out) as wb:
        read = wb["Data"].data_validations
    assert [_fields(v) for v in read] == [
        ("list", None, '"Open,Closed"', None, True, False, True, True, "stop", None, "A1:A5",
         False),
        ("whole", None, "0", "10", True, False, True, True, "warning", "0 to 10", "B1:B5 B8:C9",
         False),
        ("list", None, "Lists!$A$1:$A$2", None, True, False, True, True, "stop", None, "D1:D5",
         True),
    ]  # fmt: skip


def test_validation_in_the_extension_joins_the_sheet_s(tmp_path):
    base, first, out = _base(tmp_path), tmp_path / "first.xlsx", tmp_path / "out.xlsx"
    rule = DataValidation("list", formula1="Lists!$A$1:$A$2", extension=True)
    with xlio.edit.open(base) as package:
        package.sheet("Data").add_data_validation([(1, 1, 2, 1)], rule)
        package.save(first)
    with xlio.edit.open(first) as package:
        sheet = package.sheet("Data")
        sheet.add_data_validation([(1, 2, 2, 2)], rule)
        sheet.add_data_validation([(1, 3, 2, 3)], DataValidation("whole", formula1="1"))
        package.save(out)
    xml = _sheet_xml(out)
    assert xml.count("{CCE6A557-97BC-4b89-ADB6-D9C93CAAB3DF}") == 1
    assert '<x14:dataValidations count="2"' in xml
    with xlio.open(out) as wb:
        assert [v.sqref for v in wb["Data"].data_validations] == ["C1:C2", "A1:A2", "B1:B2"]


def test_three_kinds_on_one_sheet_go_in_schema_order(tmp_path):
    base, out = _base(tmp_path), tmp_path / "out.xlsx"
    with xlio.edit.open(base) as package:
        sheet = package.sheet("Data")
        name = sheet.add_table(3, 1, 4, 2, columns=_columns("A", "B"))
        sheet.set_hyperlink(1, 1, 1, 1, EXTERNAL)
        sheet.add_data_validation([(6, 1, 6, 1)], DataValidation("whole", formula1="1"))
        sheet.add_data_validation([(7, 1, 7, 1)], VALIDATIONS[2][1])
        package.save(out)
    xml = _sheet_xml(out)
    order = re.findall(
        r"<(sheetData|dataValidations|hyperlinks|pageMargins|tableParts|extLst)\b", xml
    )
    assert order == ["sheetData", "dataValidations", "hyperlinks", "pageMargins", "tableParts",
                     "extLst"]  # fmt: skip
    with xlio.open(out) as wb:
        sheet_read = wb["Data"]
        assert [t.name for t in sheet_read.tables] == [name]
        assert len(sheet_read.hyperlinks) == 1
        assert len(sheet_read.data_validations) == 2


def test_the_reader_reads_what_excel_saved():
    """Capture ``add_parts``: the validations Excel saved, read as written."""
    root = Path(__file__).parent / "captures" / "add_parts.tsv"
    rows = [line.split("\t") for line in root.read_text(encoding="utf-8").splitlines()]
    block = next(r[3] for r in rows if r[:3] == ["validation saved", "sheet", "dataValidations"])
    ext = next(r[3] for r in rows if r[:3] == ["validation saved", "sheet", "extLst 0"])
    import xml.etree.ElementTree as ET

    from xlio._datavalidation import read_data_validations

    main = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
    revision = "http://schemas.microsoft.com/office/spreadsheetml/2014/revision"
    wrapped = f'<w xmlns="{main}" xmlns:xr="{revision}">{block}</w>'
    element = ET.fromstring(wrapped)[0]
    ext_element = ET.fromstring(f'<w xmlns="{main}" xmlns:xr="{revision}">{ext}</w>')[0][0]
    read = read_data_validations([element], [(ext_element.get("uri", ""), ext_element)])
    assert [(v.type, v.sqref, v.extension) for v in read] == [
        ("list", "A1:A5", False),
        ("whole", "B1:B5", False),
        ("custom", "C1:C5", False),
        ("textLength", "E1:E5", False),
        ("list", "D1:D5", True),
    ]
    assert read[1].error_style == "warning"
    assert read[1].prompt == "0 to 10"
    assert read[3].operator == "lessThanOrEqual"
    assert not read[3].show_error_message
    assert read[4].formula1 == "Lists!$A$1:$A$2"


def test_a_table_without_a_header_row_is_refused(tmp_path):
    """Capture ``table_ui``: Excel inserts a header row instead, a cell edit for the caller."""
    with xlio.edit.open(_base(tmp_path)) as package, pytest.raises(ValueError, match="header"):
        package.sheet("Data").add_table(1, 1, 3, 2, columns=_columns("A", "B"), header=False)


@pytest.mark.parametrize("default", ["TableStyleLight3", "TableStyleMedium2"])
def test_a_table_takes_the_workbook_s_default_style(tmp_path, default):
    """Capture ``table_ui``: the style is the workbook's ``defaultTableStyle``."""
    base, out = _base(tmp_path), tmp_path / "out.xlsx"
    with zipfile.ZipFile(base) as z:
        parts = {n: z.read(n) for n in z.namelist()}
    styles = parts["xl/styles.xml"].decode()
    parts["xl/styles.xml"] = re.sub(r'defaultTableStyle="[^"]*"', f'defaultTableStyle="{default}"',
                                    styles).encode()  # fmt: skip
    with zipfile.ZipFile(base, "w") as z:
        for n, data in parts.items():
            z.writestr(n, data)
    with xlio.edit.open(base) as package:
        package.sheet("Data").add_table(1, 1, 2, 1, columns=_columns("link"))
        package.sheet("Data").add_table(4, 1, 5, 1, columns=_columns("x"),
                                        style=xlio.TableStyleInfo("TableStyleDark1"))  # fmt: skip
        package.save(out)
    with xlio.open(out) as wb:
        assert [t.style for t in wb["Data"].tables] == [
            xlio.TableStyleInfo(default, False, False, True, False),
            xlio.TableStyleInfo("TableStyleDark1"),
        ]


def test_a_column_name_s_escapes_are_decoded_and_written_back(tmp_path):
    base, out = _base(tmp_path), tmp_path / "out.xlsx"
    with xlio.edit.open(base) as package:
        package.sheet("Data").add_table(3, 1, 4, 2, columns=_columns("Line\nTwo", "x_x0041_y"))
        package.save(out)
    xml = zipfile.ZipFile(out).read("xl/tables/table1.xml").decode()
    assert 'name="Line_x000a_Two"' in xml
    assert 'name="x_x005F_x0041_y"' in xml
    with xlio.open(out) as wb:
        (table,) = wb["Data"].tables
    assert [c.name for c in table.columns] == ["Line\nTwo", "x_x0041_y"]
