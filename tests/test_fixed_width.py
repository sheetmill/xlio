"""Fixed-width text as Excel opens it (capture ``fixed_width``, both platforms).

Each capture holds every cell of the rows and columns each case can fill, and one column past
them; ``read_fixed_width`` must read each cell as Excel held it while open, on the Mac and on
Windows: its value, its kind and its built-in number format.
"""

from __future__ import annotations

import dataclasses
import datetime
import io
import re
from pathlib import Path

import pytest
from capture.fixed_width import COLUMNS, WINDOWS_COLUMNS, Case, cases, job_cases

import xlio

CAPTURE = Path(__file__).with_name("captures") / "fixed_width.tsv"
MAC_CASES = [c for c in cases() if not c.windows_only]  # the Mac has no code-page origin


def rows() -> list[dict[str, str]]:
    lines = CAPTURE.read_text(encoding="utf-8").splitlines()
    header = next(line.split("\t") for line in lines if line.startswith("case\t"))
    assert header == COLUMNS
    return [
        dict(zip(header, line.split("\t"), strict=True))
        for line in lines
        if line and not line.startswith(("#", "case\t"))
    ]


def test_every_cell_of_every_case_is_captured():
    captured = rows()
    for case in MAC_CASES:
        mine = [r for r in captured if r["case"] == case.name]
        assert {r["outcome"] for r in mine} == {"opened"}, case.name
        n, m = case.size()
        assert [(int(r["row"]), int(r["column"])) for r in mine] == [
            (i, j) for i in range(1, n + 1) for j in range(1, m + 1)
        ], case.name
    assert {r["case"] for r in captured} == {c.name for c in MAC_CASES}


# The reader against the capture: every cell of every case, read with the case's breaks.
FORMATS = {"General": 0, "@": 49, "m/d/yy": 14, "d-mmm": 16, "h:mm": 20, "h:mm AM/PM": 18,
           "#,##0.00": 4, "0.00E+00": 11, "0%": 9, "# ?/?": 12}  # fmt: skip
TODAY = datetime.date(2026, 11, 28)  # the capture's date: "Jan 2" and "1/2" take its year


def unescaped(s: str) -> str:
    return re.sub(r"\\(.)", lambda m: {"t": "\t", "n": "\n", "r": "\r"}.get(m[1], m[1]), s)


def options_of(case: Case) -> xlio.FixedWidthOptions:
    """The case's breaks as options; a case with none takes the default fields."""
    encoding = {"utf-8": None, "ascii": None}.get(case.encoding, case.encoding)
    if case.origin == "65001":  # Windows' UTF-8 origin: what encoding="utf-8" reads
        encoding = "utf-8"
    options = xlio.FixedWidthOptions(start_row=case.start_row, encoding=encoding, today=TODAY)
    if not case.breaks:
        return options
    fields = tuple(xlio.Field(p, t.lower()) for p, t in case.breaks)  # type: ignore[arg-type]
    return dataclasses.replace(options, fields=fields)


@pytest.mark.parametrize("case", MAC_CASES, ids=lambda c: c.name)
def test_each_case_reads_as_excel_for_mac_opens_it(case):
    captured = [r for r in rows() if r["case"] == case.name]
    with xlio.read_fixed_width(io.BytesIO(case.data()), options_of(case), platform="mac") as wb:
        cells = {(c.row, c.column): c for c in wb.sheets[0].cells()}
        formats = wb.styles.cell_formats
    for r in captured:
        at = (int(r["row"]), int(r["column"]))
        cell, shown, formula = cells.get(at), unescaped(r["shown"]), unescaped(r["formula"])
        where = (case.name, at, r["shown"], r["class"], r["formula"])
        if (
            formula.startswith("=") and r["number format"] != "@"
        ):  # a formula, its class its result's
            assert cell is not None, where
            assert cell.formula is not None, where
            assert "=" + cell.formula.text == formula, where
        elif r["class"] == "Unicode text":
            if formula == "":
                assert cell is None, where
                continue
            assert (cell.type, cell.value) == ("s", formula), where  # type: ignore[union-attr]
        elif r["class"] in ("real", "date"):
            assert cell is not None, where
            assert cell.type == "n", where
            assert cell.value == pytest.approx(float(formula), rel=1e-14), where
        elif r["class"] == "boolean":
            assert (cell.type, cell.value) == ("b", formula == "TRUE"), where  # type: ignore[union-attr]
        else:
            assert r["class"] == "missing value", where  # an error
            assert (cell.type, str(cell.value)) == ("e", shown), where  # type: ignore[union-attr]
        if r["number format"] in FORMATS:
            assert formats[cell.style].number_format_id == FORMATS[r["number format"]], where  # type: ignore[union-attr]


def read(lines: list[str], options: xlio.FixedWidthOptions, data: bytes | None = None) -> dict:
    raw = data if data is not None else "".join(f"{x}\r\n" for x in lines).encode("cp1252")
    with xlio.read_fixed_width(io.BytesIO(raw), options) as wb:
        return {(c.row, c.column): c.value for c in wb.sheets[0].cells()}


def test_no_fields_given_reads_each_line_as_one_cell():
    """As Excel does given no breaks (case ``no breaks``): one General field at 0."""
    assert xlio.FixedWidthOptions().fields == (xlio.Field(0),)
    data = b"  abc def \r\n12\r\n"
    with xlio.read_fixed_width(io.BytesIO(data)) as wb:
        assert [(c.row, c.value) for c in wb.sheets[0].cells()] == [(1, "abc def"), (2, 12.0)]


def test_from_widths_cuts_one_field_after_another():
    options = xlio.FixedWidthOptions.from_widths([3, 2, 4], ["text", "skip"], start_row=2)
    assert options.fields == (xlio.Field(0, "text"), xlio.Field(3, "skip"), xlio.Field(5))
    assert options.start_row == 2
    assert read(["header", "001xx1234tail"], options) == {(1, 1): "001", (1, 2): "1234tail"}


def test_utf_8_named_counts_characters():
    data = "日本語abc\r\n".encode()
    options = xlio.FixedWidthOptions(fields=(xlio.Field(0), xlio.Field(2)), encoding="utf-8")
    assert read([], options, data) == {(1, 1): "日本", (1, 2): "語abc"}


def test_the_text_options_apply_to_general_fields():
    fields = (xlio.Field(0), xlio.Field(6))
    lines = ["=1+1  007   "]
    as_text = xlio.FixedWidthOptions(fields=fields, formulas="text", conversions="none")
    assert read(lines, as_text) == {(1, 1): "=1+1", (1, 2): "007"}
    # A1 a formula without a cached value, as Excel holds it before calculating
    assert read(lines, xlio.FixedWidthOptions(fields=fields)) == {(1, 1): None, (1, 2): 7.0}


@pytest.mark.parametrize(
    ("make", "message"),
    [
        (lambda: xlio.Field(-1), "non-negative int"),
        (lambda: xlio.Field(True), "non-negative int"),
        (lambda: xlio.Field(0, "MDY"), "not a field type"),
        (lambda: xlio.FixedWidthOptions(fields=()), "one or more Field"),
        (lambda: xlio.FixedWidthOptions(fields=(0, 3)), "one or more Field"),
        (lambda: xlio.FixedWidthOptions(fields=(xlio.Field(0),), start_row=0), "positive int"),
        (lambda: xlio.FixedWidthOptions.from_widths([3, 0]), "positive int"),
        (lambda: xlio.FixedWidthOptions.from_widths([3], ["text", "text"]), "more types"),
    ],
)
def test_options_excel_could_not_take_are_refused(make, message):
    with pytest.raises(ValueError, match=message):
        make()


# The Windows job (capture ``windows/fixed_width``): the same cells, read through Value2.
WINDOWS_CAPTURE = Path(__file__).with_name("captures") / "windows" / "fixed_width.tsv"
JOB_CASES = [c for _, c in job_cases()]


def windows_rows() -> list[dict[str, str]]:
    lines = WINDOWS_CAPTURE.read_text(encoding="utf-8").splitlines()
    header = next(line.split("\t") for line in lines if line.startswith("case\t"))
    assert header == WINDOWS_COLUMNS
    return [dict(zip(header, line.split("\t"), strict=True)) for line in lines
            if line and not line.startswith(("#", "case\t"))]  # fmt: skip


def test_the_windows_job_holds_every_cell_of_its_cases():
    captured = windows_rows()
    assert {r["outcome"] for r in captured} == {"opened"}
    for case in JOB_CASES:
        n, m = case.size()
        mine = [(int(r["row"]), int(r["column"])) for r in captured if r["case"] == case.name]
        assert mine == [(i, j) for i in range(1, n + 1) for j in range(1, m + 1)], case.name


@pytest.mark.parametrize("case", JOB_CASES, ids=lambda c: c.name)
def test_each_case_reads_as_excel_for_windows_opens_it(case):
    captured = [r for r in windows_rows() if r["case"] == case.name]
    with xlio.read_fixed_width(io.BytesIO(case.data()), options_of(case)) as wb:
        cells = {(c.row, c.column): c for c in wb.sheets[0].cells()}
    for r in captured:
        at = (int(r["row"]), int(r["column"]))
        cell, formula = cells.get(at), unescaped(r["formula"])
        kind, _, value = r["value2"].partition(":")
        where = (case.name, at, r["shown"], r["value2"], r["formula"])
        if formula.startswith("=") and r["number format"] != "@":
            assert cell is not None, where
            assert cell.formula is not None, where
            assert "=" + cell.formula.text == formula, where
        elif kind == "empty":
            assert cell is None, where
        elif kind == "number":
            assert cell is not None, where
            assert cell.type == "n", where
            assert cell.value == pytest.approx(float(value), rel=1e-14), where
        elif kind == "text":
            assert (cell.type, cell.value) == ("s", unescaped(value)), where  # type: ignore[union-attr]
        elif kind == "bool":
            assert (cell.type, cell.value) == ("b", value == "True"), where  # type: ignore[union-attr]
        else:
            assert r["value2"].startswith("error "), where
            assert (cell.type, str(cell.value)) == ("e", r["shown"]), where  # type: ignore[union-attr]
