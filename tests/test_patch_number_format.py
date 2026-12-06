"""``CellEdit.number_format``: a number format merged into an edited cell's own format.

Against captures ``style_apply`` (Format Cells' number format, Excel for Mac) and ``table_dxf``
(the cells a typed formula fills in a table column, both platforms).
"""

from __future__ import annotations

import re
import zipfile
from pathlib import Path

import pytest

pytest.importorskip("xlsxwriter")
from capture import table_calc, table_dxf
from capture.style_apply import records

import xlio
from tests.test_restyle import BASE, captured
from xlio import CellEdit

CAPTURES = Path(__file__).parent / "captures"


@pytest.mark.parametrize(
    ("case", "formats"),
    [
        ("numfmt new", {(2, 2): "0.000"}),
        ("numfmt twice", {(2, 2): "0.000", (3, 2): "0.000"}),
        ("numfmt builtin", {(2, 2): "0.00%"}),
        ("numfmt existing", {(2, 2): "#,##0.0"}),
    ],
)
def test_a_number_format_is_merged_as_format_cells_merges_it(tmp_path, case, formats):
    """The cells keep their content; their formats and ``styles.xml`` are Excel's."""
    with xlio.open(BASE) as book:
        values = {(c.row, c.column): c.value for c in book["Data"].cells()}
    edits = {at: CellEdit(None, values.get(at), number_format=code) for at, code in formats.items()}
    out = tmp_path / "out.xlsx"
    xlio.patch(BASE, out, cells={"Data": edits}, full_calc_on_load=False)
    assert records(out.read_bytes()) == captured()[case]


def _excel(case: str, platform: str = "") -> dict[tuple[str, str], str]:
    path = CAPTURES / platform / "table_dxf.tsv"
    rows = [line.split("\t") for line in path.read_text("utf-8").splitlines()
            if not line.startswith("#")]  # fmt: skip
    return {(r[1], r[2]): r[3] for r in rows if r[0] == case}


def _style(cell: str) -> str:
    m = re.search(r'\bs="(\d+)"', cell.split(">", 1)[0])
    return m[1] if m else "0"


@pytest.mark.parametrize("platform", ["", "windows"])
@pytest.mark.parametrize("case", ["typed later", "typed first", "typed bold", "every row"])
def test_the_cells_a_fill_formats_take_excels_formats(tmp_path, case, platform):
    """Given the typed cell's number format where a filled cell has none of its own, as
    xlrecalc's fill decides, each cell's ``s`` and the cell formats are Excel's."""
    options, actions = table_dxf.CASES[case]
    # XlsxWriter stores 0.00 as a custom format; Excel opened it as built-in 2, as written here
    options = tuple(o.replace(" 0.00", " 2") if o.endswith(" 0.00") else o for o in options)
    ((_, typed, _),) = actions
    own = {option.split()[0] for option in options}
    code = "0.00"  # the typed cell's in every case here
    base, out = tmp_path / "base.xlsx", tmp_path / "out.xlsx"
    table_calc._book(base, options)
    cells = {
        (r, 5): CellEdit(f"C{r}*D{r}", None, number_format=None if f"E{r}" in own else code)
        for r in range(3, 8)
    }
    xlio.patch(base, out, cells={"Data": cells})
    excel = _excel(case, platform)
    assert typed in own
    with zipfile.ZipFile(out) as z:
        sheet = z.read("xl/worksheets/sheet1.xml").decode()
        styles = z.read("xl/styles.xml").decode()
    for r in range(3, 8):
        ours = re.search(rf'<c r="E{r}"[^>]*>', sheet)
        assert ours is not None
        assert _style(ours[0]) == _style(excel["cell", f"E{r}"]), (case, r)
    m = re.search(r"<cellXfs\b.*?</cellXfs>", styles, re.S)
    assert m is not None
    assert m[0] == excel["styles", "cellXfs"]


def test_a_built_in_id_and_a_refused_one(tmp_path):
    base, out = tmp_path / "base.xlsx", tmp_path / "out.xlsx"
    table_calc._book(base, ())
    xlio.patch(base, out, cells={"Data": {(3, 5): CellEdit(None, 1.5, number_format=10)}})
    with zipfile.ZipFile(out) as z:
        styles = z.read("xl/styles.xml").decode()
    assert (
        '<xf numFmtId="10" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>'
        in styles
    )
    with pytest.raises(ValueError, match="not a built-in number format id"):
        xlio.patch(base, tmp_path / "no.xlsx",
                   cells={"Data": {(3, 5): CellEdit(None, 1.5, number_format=82)}})  # fmt: skip
    assert not (tmp_path / "no.xlsx").exists()
