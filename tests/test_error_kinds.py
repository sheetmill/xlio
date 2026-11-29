"""Every error Excel holds, read on both platforms while the workbook is open.

Captures ``error_kinds`` (the Mac's) and ``windows/error_kinds`` (``capture/error_kinds.py``):
the text A1 and ``=A1`` show, ``ERROR.TYPE`` of each, ``ISERROR`` and ``VALUETOTEXT`` agree row
by row on the two platforms, and the cases are the generator's. Each case reads as the pair Excel
held (A1's text and ``ERROR.TYPE``), or is refused where Excel refused it; the writer writes a
pair as text only where a ``plain`` row shows Excel reads that text back as the same pair.
"""

from __future__ import annotations

import io
import zipfile
from pathlib import Path

import pytest

import xlio
from tests.test_read import package

pytest.importorskip("openpyxl")
from capture.error_kinds import FIELDS, ODD_TYPES, files

CAPTURES = Path(__file__).with_name("captures")
SHARED = ("outcome", "A1 shown", "=A1 shown", "ERROR.TYPE(A1)", "ISERROR(A1)",
          "ERROR.TYPE(=A1)", "VALUETOTEXT(A1)")  # fmt: skip


def rows(path: Path) -> dict[str, dict[str, str]]:
    lines = [line.split("\t") for line in path.read_text(encoding="utf-8").splitlines()]
    header = next(line for line in lines if line[0] == "case")
    return {
        line[0]: dict(zip(header, line, strict=True))
        for line in lines
        if len(line) == len(header) and line[0] != "case" and not line[0].startswith("# ")
    }


NOT_YET = {f"rich errorType {v!r} sub 0" for v in ODD_TYPES}  # cases the captures do not hold yet


def test_both_platforms_hold_every_case_alike():
    mac, windows = rows(CAPTURES / "error_kinds.tsv"), rows(CAPTURES / "windows/error_kinds.tsv")
    fs = files()
    cases = {*fs.xlsx, *(f"csv {f} {x}" for f in fs.csv for x in FIELDS)} - NOT_YET
    assert set(mac) == set(windows) == cases
    assert {c: [mac[c][k] for k in SHARED] for c in cases} == {
        c: [windows[c][k] for k in SHARED] for c in cases
    }


PLATFORMS = {"mac": CAPTURES / "error_kinds.tsv", "windows": CAPTURES / "windows/error_kinds.tsv"}


def held(row: dict[str, str]) -> object:
    """The value Excel held in A1 while open: the error's pair, or the control's number."""
    if row["ISERROR(A1)"] == "TRUE":
        return xlio.ErrorCode(row["A1 shown"], int(row["ERROR.TYPE(A1)"]))
    return float(row["A1 shown"])


def a1(data: bytes) -> object:
    with xlio.open(io.BytesIO(data)) as wb:
        return next(c.value for c in wb.sheets[0].cells() if (c.row, c.column) == (1, 1))


@pytest.mark.parametrize("platform", list(PLATFORMS))
def test_each_workbook_reads_as_excel_holds_it_open(platform):
    captured = rows(PLATFORMS[platform])
    for case, (_, data) in files().xlsx.items():
        if case in NOT_YET:
            continue
        row = captured[case]
        if row["outcome"] == "refused":
            with pytest.raises(xlio.PackageError):
                a1(data)
        else:
            assert row["outcome"] == "opened", case
            got = a1(data)
            assert (type(got), got) == (type(held(row)), held(row)), case


@pytest.mark.parametrize("platform", list(PLATFORMS))
def test_each_csv_field_reads_as_excel_holds_it_open(platform):
    captured = rows(PLATFORMS[platform])
    for f, (_, data) in files().csv.items():
        with xlio.read_csv(io.BytesIO(data), platform=platform) as wb:
            cells = {c.row: c for c in wb.sheets[0].cells()}
        for r, field in enumerate(FIELDS, start=1):
            row = captured[f"csv {f} {field}"]
            if row["ISERROR(A1)"] == "TRUE":
                assert (cells[r].type, cells[r].value) == ("e", held(row)), row
            else:
                assert (cells[r].type, cells[r].value) == ("s", row["A1 shown"]), row


def test_an_error_is_written_as_text_only_when_it_reads_back_as_itself(tmp_path):
    """``patch`` writes an error as its text when a ``<v>`` holding that text opens as the same
    pair (the ``plain`` rows); any other pair Excel holds is written ``#VALUE!``, which a file can
    hold without a rich value. ``plain #BUSY!`` opens as ERROR.TYPE 0, so that pair is written
    as text and BUSY's 16 is not."""
    captured = rows(PLATFORMS["mac"])
    as_text = {
        held(r) for c, r in captured.items() if c.startswith("plain ") and r["outcome"] == "opened"
    }
    assert xlio.ErrorCode("#BUSY!", 0) in as_text
    assert xlio.ErrorCode.BUSY not in as_text
    pairs = {held(r) for r in captured.values() if r["ISERROR(A1)"] == "TRUE"}
    src = tmp_path / "book.xlsx"
    src.write_bytes(package('<row r="1"><c r="A1"><v>1</v></c></row>'))
    for pair in sorted(pairs, key=repr):
        out = tmp_path / "out.xlsx"
        xlio.patch(src, out, cells={"Data": {(1, 1): xlio.CellEdit(None, pair)}})
        with zipfile.ZipFile(out) as z:
            xml = z.read("xl/worksheets/sheet1.xml").decode()
        text = pair.text if pair in as_text else "#VALUE!"
        assert f'<c r="A1" t="e"><v>{text}</v></c>' in xml, pair
        assert a1(out.read_bytes()) == (pair if pair in as_text else xlio.ErrorCode.VALUE)


@pytest.mark.parametrize(
    ("new", "changed"),
    [(xlio.ErrorCode("#BUSY!", 0), 0), (xlio.ErrorCode.BUSY, 1), (xlio.ErrorCode.NA, 1)],
)
def test_a_cached_error_is_unchanged_only_by_its_pair(tmp_path, new, changed):
    src = tmp_path / "book.xlsx"
    src.write_bytes(package('<row r="1"><c r="A1" t="e"><f>X1</f><v>#BUSY!</v></c></row>'))
    out = tmp_path / "out.xlsx"
    assert xlio.patch(src, out, cached={"Data": lambda r, c: new}) == changed
    assert a1(out.read_bytes()) == (new if new != xlio.ErrorCode.BUSY else xlio.ErrorCode.VALUE)
