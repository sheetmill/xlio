"""Text holding control characters, or written like an escape, in the parts xlio writes.

Capture ``pivot_control_text``: Excel writes such text in a pivot cache's and a table's attributes
as ``_xhhhh_``, and the underscore of a literal ``_xHHHH_`` as ``_x005f_``.
"""

from __future__ import annotations

import io
import re
from pathlib import Path

import pytest
from capture import pivot_control_text as suite

import xlio
import xlio.edit
from tests.test_pivot_refresh import CAPTURES, _captured, _rows
from xlio._cells import unescape
from xlio._write import attribute_escape

pytest.importorskip("xlsxwriter")
_EVERY = "".join(chr(k) for k in range(32))
_LITERAL = [
    "_x0041_",
    "_x005F_",
    "_X0041_",
    "_x004_",
    "_x0041",
    "a_x0002_b",
    "_x005f_x0041_",
    "__x0041__",
]


@pytest.mark.parametrize("text", [_EVERY, *_LITERAL, *(f"a{chr(k)}b" for k in range(32))])
def test_an_attribute_s_text_reads_back_as_written(text):
    written = attribute_escape(text)
    assert not re.search(r"[\x00-\x1f]", written)
    assert unescape(re.sub("&quot;", '"', written).replace("&lt;", "<").replace("&gt;", ">")
                    .replace("&amp;", "&")) == text  # fmt: skip


def _excel(case: str) -> list[list[str]]:
    return _rows(CAPTURES / "windows" / f"{suite.SUITE}.tsv", case)


def _part(rows: list[list[str]], name: str) -> str:
    return next(r[2] for r in rows if r[0] == "part" and name in r[1])


def _built(tmp_path: Path, case: str) -> bytes:
    """The case's table built by xlio over the case's base, from what Excel's computed."""
    base = suite.bases(tmp_path)[case]
    refresh = _captured(_excel(case))
    out = io.BytesIO()
    with xlio.edit.open(base) as package:
        package.sheet("Pivot").add_pivot_table(
            f"Data!A1:B{len(suite.TEXTS) + 1}", refresh, row=3, column=1, name="PT",
            rows=[suite.CASES[case]], values=[("Value", "sum")],
        )  # fmt: skip
        package.save_to(out)
    return out.getvalue()


@pytest.mark.parametrize("case", list(suite.CASES))
def test_a_pivot_table_over_such_text_as_excel_writes_it(tmp_path, case):
    """Its cache's items and field names in Excel's form, read back as the cells hold them."""
    data = _built(tmp_path, case)
    ours = _split(data)
    for name, pattern in (("pivotCacheDefinition", r'<cacheField name="[^"]*"|<s v="[^"]*"/>'),
                          ("pivotTables/", r' n="[^"]*"| name="[^"]*"')):  # fmt: skip
        assert re.findall(pattern, _part(ours, name)) == re.findall(
            pattern, _part(_excel(case), name)
        )
    with xlio.open(io.BytesIO(data)) as book:
        (table,) = book["Pivot"].pivot_tables
        field = table.cache.fields[0]
        assert field.name == suite.CASES[case]
        assert {v for v in field.items if isinstance(v, str)} <= set(suite.TEXTS)
        held = {str(r[0]).casefold() for r in table.cache.records()}
        assert held == {t.casefold() for t in suite.TEXTS}  # one item, case aside, as in Excel
        labels = {c.value for c in book["Pivot"].cells() if c.column == 1 and c.row > 3}
        assert set(suite.TEXTS) - {"_X0041_"} <= labels  # one item, case aside, as in Excel


@pytest.mark.parametrize("case", list(suite.CASES))
def test_a_refresh_of_such_a_table_keeps_its_text(tmp_path, case):
    data = _built(tmp_path, case)
    refresh = _captured(_excel(case))
    out = io.BytesIO()
    with xlio.edit.open(io.BytesIO(data)) as package:
        package.sheet("Pivot").refresh_pivot("PT", refresh)
        package.save_to(out)
    assert _split(out.getvalue()) == _split(data) or _cache(out.getvalue()) == _cache(data)


def _cache(data: bytes) -> list[str]:
    return re.findall(r'<cacheField name="[^"]*"|<s v="[^"]*"/>',
                      _part(_split(data), "pivotCacheDefinition"))  # fmt: skip


def _split(data: bytes) -> list[list[str]]:
    from capture import pivot_refresh

    return pivot_refresh.records(data)


def _base() -> bytes:
    import xlsxwriter

    out = io.BytesIO()
    wb = xlsxwriter.Workbook(out, {"in_memory": True})
    sheet = wb.add_worksheet("Data")
    sheet.write_string(0, 0, "a\x02b")  # a stored text, escaped: a_x0002_b
    for r in range(1, 4):
        sheet.write_number(r, 0, r)
    wb.close()
    return out.getvalue()


def _parses(data: bytes) -> None:
    import xml.parsers.expat
    import zipfile

    with zipfile.ZipFile(io.BytesIO(data)) as z:
        for name in z.namelist():
            if name.endswith((".xml", ".rels", ".vml")):
                xml.parsers.expat.ParserCreate().Parse(z.read(name), True)


def _edited(change) -> bytes:  # type: ignore[no-untyped-def]
    out = io.BytesIO()
    with xlio.edit.open(io.BytesIO(_base())) as package:
        change(package)
        package.save_to(out)
    _parses(out.getvalue())
    return out.getvalue()


_TEXTS = [_EVERY.replace("\x00", ""), *_LITERAL, "a\x02b"]


@pytest.mark.parametrize("text", _TEXTS)
def test_a_cell_s_text_reads_back_as_written(text):
    """A literal ``_xHHHH_`` is not the stored text whose escape it spells."""
    data = _edited(lambda p: p.sheet("Data").set(6, 1, text))
    with xlio.open(io.BytesIO(data)) as book:
        held = {c.row: c.value for c in book["Data"].cells("A1:A6")}
        assert (held[6], held[1]) == (text, "a\x02b")


@pytest.mark.parametrize("text", _TEXTS)
def test_texts_of_links_rules_validations_notes_and_pages_read_back(text):
    from xlio.edit import NoteBox, PageSetupChange

    box = NoteBox((1, 15, 0, 2, 3, 31, 4, 1), 59.25, 1.5, 108, 59.25)

    def change(package: xlio.edit.Package) -> None:
        sheet = package.sheet("Data")
        sheet.set_hyperlink(2, 1, 2, 1, xlio.Hyperlink(ref="A2", location="Data!A1", display=text,
                                                       tooltip=text))  # fmt: skip
        sheet.add_conditional_format([(1, 1, 4, 1)], xlio.Rule(
            "containsText", operator="containsText", text=text, formulas=("A1=1",)))  # fmt: skip
        sheet.add_data_validation([(1, 2, 4, 2)], xlio.DataValidation(
            type="whole", operator="greaterThan", formula1="0", prompt=text, prompt_title=text,
            error=text, error_title=text))  # fmt: skip
        sheet.set_note(5, 1, text, author="me", box=box)
        sheet.set_page_setup(PageSetupChange(header_footer=xlio.HeaderFooter(odd_header=text)))
        package.book.set_name("Nm", "Data!$A$1", comment=text)

    with xlio.open(io.BytesIO(_edited(change))) as book:
        sheet = book["Data"]
        (link,) = sheet.hyperlinks
        assert (link.display, link.tooltip) == (text, text)
        assert [r.text for f in sheet.conditional_formats for r in f.rules] == [text]
        (rule,) = sheet.data_validations
        assert (rule.prompt, rule.prompt_title, rule.error, rule.error_title) == (text,) * 4
        assert [n.text.text for n in sheet.comments] == [text]
        assert sheet.page_setup.header_footer.odd_header == text


def test_formulas_given_in_file_form_keep_it():
    """A control character, which a file cannot hold, is written escaped; nothing else changes."""
    formula = 'A1="a_x0041_b\x02"'
    data = _edited(lambda p: p.sheet("Data").add_conditional_format(
        [(1, 1, 4, 1)], xlio.Rule("expression", formulas=(formula,))))  # fmt: skip
    with xlio.open(io.BytesIO(data)) as book:
        (fmt,) = book["Data"].conditional_formats
        assert fmt.rules[0].formulas == ('A1="a_x0041_b_x0002_"',)


@pytest.mark.parametrize("where", ["comment", "reply", "link", "sheet"])
def test_text_a_part_cannot_hold_is_refused_by_name(where):
    from xlio.edit import NoteBox

    box = NoteBox((1, 15, 0, 2, 3, 31, 4, 1), 59.25, 1.5, 108, 59.25)

    def call(package: xlio.edit.Package) -> None:
        sheet = package.sheet("Data")
        if where == "comment":
            sheet.add_comment(5, 1, "a\x02b", author="me", box=box)
        elif where == "reply":
            sheet.add_reply(5, 1, "ok", author="m\x02e")
        elif where == "link":
            sheet.set_hyperlink(2, 1, 2, 1, xlio.Hyperlink(ref="A2", target="http://x/\x02"))
        else:
            package.book.create_sheet("a\x02b")

    with (
        xlio.edit.open(io.BytesIO(_base())) as package,
        pytest.raises(ValueError, match=r"control character|not a sheet name"),
    ):
        call(package)
