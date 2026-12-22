"""Part names differing only in case from what the relationships give: found as Excel finds them."""

from __future__ import annotations

import io
import string
import zipfile

import pytest
from capture.part_name_case import CASES, base, records

import xlio
import xlio.edit
from tests.test_pivot_refresh import CAPTURES, _rows

pytest.importorskip("xlsxwriter")  # the capture module builds its bases with it


@pytest.mark.parametrize("folder", ["windows", ""])
@pytest.mark.parametrize("case", list(CASES))
def test_a_part_named_in_another_case_is_read_as_excel_reads_it(folder, case):
    """Capture part_name_case: Excel opens each package without a repair on both platforms and
    reads its cells, text, bold format and formula as in the package named consistently; xlio
    reads the same."""
    excel = [r[1:] for r in _rows(CAPTURES / folder / "part_name_case.tsv", case)
             if r[0] == "cell"]  # fmt: skip
    plain = [r[1:] for r in _rows(CAPTURES / folder / "part_name_case.tsv", "plain")
             if r[0] == "cell"]  # fmt: skip
    assert excel == plain
    assert len(excel) == 3
    ours = [r[1:] for r in records(base(case)) if r[0] == "cell"]
    assert ours == excel
    assert xlio.check(io.BytesIO(base(case))) is None


@pytest.mark.parametrize("case", list(CASES))
def test_an_edit_of_such_a_package_keeps_its_names_and_its_cells(case):
    out = io.BytesIO()
    with xlio.edit.open(io.BytesIO(base(case))) as package:
        package.sheet("Data").set(1, 2, 7.0)
        package.save_to(out)
    with zipfile.ZipFile(io.BytesIO(base(case))) as z:
        stored = sorted(z.namelist())
    with zipfile.ZipFile(out) as z:
        assert sorted(z.namelist()) == stored
    with xlio.open(io.BytesIO(out.getvalue())) as book:
        assert [(c.row, c.column, c.value) for c in book["Data"].cells()] == [
            (1, 1, "North"), (1, 2, 7.0), (2, 1, 42.0), (3, 1, 84.0)]  # fmt: skip


def test_two_stored_names_that_differ_only_in_case_match_neither():
    """xlio's choice, not captured: a name the relationships give that is stored twice in other
    cases is ambiguous, and is found as missing (the sheet refused when it is read)."""
    out = io.BytesIO()
    with zipfile.ZipFile(io.BytesIO(base("sheet_target"))) as z, zipfile.ZipFile(out, "w") as w:
        for info in z.infolist():
            w.writestr(info, z.read(info))
            if info.filename == "xl/worksheets/sheet1.xml":
                w.writestr("xl/worksheets/Sheet1.xml", z.read(info))
    book = xlio.open(io.BytesIO(out.getvalue()))
    with book, pytest.raises(xlio.PackageError, match="no such part"):
        list(book["Data"].cells())


@pytest.mark.parametrize(("asked", "stored"), [
    ("xl/worksheets/straße.xml", "xl/worksheets/strasse.xml"),
    ("xl/worksheets/Éte.xml", "xl/worksheets/éte.xml"),
])  # fmt: skip
def test_only_ascii_letters_compare_without_case(asked, stored):
    """ECMA-376 Part 2 (5th edition, 6.2.2.3) compares part names by ASCII case-insensitive
    matching: A-Z as a-z, every other code point as it is. So ``straße.xml`` is not
    ``strasse.xml``, nor ``É`` ``é``; a target in another case of ASCII letters still finds its
    part."""
    from xlio._package import Package, ReadLimits

    out = io.BytesIO()
    with zipfile.ZipFile(out, "w") as w:
        w.writestr(stored, b"<x/>")
    package = Package(io.BytesIO(out.getvalue()), ReadLimits())
    assert package.name(asked) == asked  # not found: left as asked
    ascii_upper = str.maketrans(string.ascii_lowercase, string.ascii_uppercase)
    assert package.name(stored.translate(ascii_upper)) == stored
