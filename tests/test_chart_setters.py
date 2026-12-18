"""xlio's chart setters against Excel making the same change (captures ``chart_features`` and
``chart_template_series``, both platforms)."""

from __future__ import annotations

import io
import re
import zipfile

import pytest
from capture.clear_ops import _one_line

import xlio
import xlio.edit
from tests.test_chart_add import BOOK, BOX
from tests.test_pivot_refresh import CAPTURES, _rows

# what differs from one save to the next: the axes' and series' ids Excel draws at random
_RANDOM = re.compile(r'((?:axId|crossAx) val=")\d+"|((?:uniqueId val|id)=")\{[^"]*\}"')


def _excel(suite: str, folder: str, case: str) -> str:
    (xml,) = [r[2] for r in _rows(CAPTURES / folder / f"{suite}.tsv", case)
              if r[0] == "part" and r[1] == "xl/charts/chart1.xml"]  # fmt: skip
    return xml


def _changed(chart: bytes, change) -> str:  # type: ignore[no-untyped-def]
    """Chart part ``chart`` added to a sheet and changed by ``change``, as written."""
    out = io.BytesIO()
    with xlio.edit.open(BOOK) as package:
        added = package.sheet("One").add_chart(chart, box=BOX)
        change(package.chart(added.part))
        package.save_to(out)
    with zipfile.ZipFile(out) as z:
        return _one_line(z.read(added.part).decode())


def _same(ours: str, excel: str) -> bool:
    return _RANDOM.sub(r"\1\2", ours) == _RANDOM.sub(r"\1\2", excel)


@pytest.mark.parametrize("folder", ["windows", ""])
@pytest.mark.parametrize("position", ["r", "b", "t", "l"])
def test_a_legend_is_added_as_excel_adds_it(folder, position):
    ours = _changed(xlio.chart_template("barChart").chart, lambda c: c.set_legend(position))
    assert _same(ours, _excel("chart_features", folder, f"legend_{position}"))


@pytest.mark.parametrize("folder", ["windows", ""])
def test_a_legend_is_removed_as_excel_removes_it(folder):
    seven = _excel("chart_template_series", folder, "barChart_col_7").encode()
    ours = _changed(seven.replace(b"\\r\\n", b"\r\n"), lambda c: c.set_legend(None))
    assert _same(ours, _excel("chart_features", folder, "legend_none"))


def test_a_legend_the_chart_has_changes_its_position_alone():
    seven = _excel("chart_template_series", "windows", "barChart_col_7").encode()
    seven = seven.replace(b"\\r\\n", b"\r\n")
    ours = _changed(seven, lambda c: c.set_legend("b"))
    assert ours == _one_line(seven.decode()).replace(
        '<c:legendPos val="r"/>', '<c:legendPos val="b"/>'
    )


@pytest.mark.parametrize(("position", "message"), [("tr", "not recorded"), ("x", "r, l, t, b")])
def test_a_position_not_written_is_refused(position, message):
    with xlio.edit.open(BOOK) as package:
        added = package.sheet("One").add_chart(xlio.chart_template("barChart").chart, box=BOX)
        with pytest.raises(ValueError, match=message):
            package.chart(added.part).set_legend(position)  # type: ignore[arg-type]
