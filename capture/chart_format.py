"""What Excel for Mac leaves of a series' own formatting: its fill set back, or other cells given.

    uv run python -m capture.chart_format mac     # tests/captures/chart_format.tsv

Each case (``CASES``) opens ``tests/files/xlcraft/chart_change_excel_mac.xlsx`` (a workbook Excel
for Mac saved, its charts formatted and without style parts), changes one chart of sheet ``Data``
through AppleScript's object model and saves a copy. Automatic fill is ``color index automatic``
of the series' interior; ``outlined`` first gives the series an outline. Other cells are a new
formula over cells the series shared nothing with: for a column, a line, a scatter and a pie
series, and for a series given markers, data labels, a point of its own or a trendline first.
``<case>_set`` makes the first change alone. Recorded: the changed chart's part, whole. Nothing
here drives Excel unless told to.
"""

from __future__ import annotations

import io
import zipfile
from pathlib import Path

from capture import cli, pivot_totals
from capture.pivot_load import _one_line

SUITE = "chart_format"
BOOK = (Path(__file__).resolve().parent.parent / "tests" / "files" / "xlcraft"
        / "chart_change_excel_mac.xlsx")  # fmt: skip
_AUTO = "set color index of interior object of series 1 of c to color index automatic\n"


def _other(name: str, categories: str, values: str) -> str:
    return f'set formula of series 1 of c to "=SERIES({name},{categories},{values},1)"\n'


_CELLS = _other("Data!$B$1", "Data!$A$2:$A$8", "Data!$D$2:$D$8")
_SCATTER = _other("Data!$B$12", "Data!$A$13:$A$16", "Data!$D$2:$D$5")
_OUTLINE = (
    "set line style of border of series 1 of c to continuous\n"
    "set color of border of series 1 of c to {192, 0, 0}\n"
)
_LINE = (
    "set line style of border of series 1 of c to continuous\n"
    "set color of border of series 1 of c to {0, 176, 80}\n"
)
_MARKERS = (
    "set marker style of series 1 of c to marker style square\nset marker size of series 1 of c "
    "to 9\nset marker background color of series 1 of c to {0, 176, 80}\n"
)
_LABELS = "set has data labels of series 1 of c to true\n"
_POINT = "set color of interior object of series point 2 of series 1 of c to {255, 0, 0}\n"
_TREND = "make new trendline at series 1 of c with properties {trendline type:linear}\n"
# case: the chart, and the statements on it (``c``)
CASES: dict[str, tuple[str, str]] = {
    "none": ("Columns", ""),
    "auto": ("Columns", _AUTO),
    "auto_bars": ("Bars", _AUTO),
    "outlined_set": ("Columns", _OUTLINE),
    "outlined_auto": ("Columns", _OUTLINE + _AUTO),
    "outlined_cells": ("Columns", _OUTLINE + _CELLS),
    "line_cells": ("Lines", _CELLS),
    "scatter_cells": ("Points", _SCATTER),
    "pie_cells": ("Share", _CELLS),
    "markers_set": ("Lines", _MARKERS),
    "markers_cells": ("Lines", _MARKERS + _CELLS),
    "labels_cells": ("Fixed", _CELLS),
    "point_set": ("Columns", _POINT),
    "point_cells": ("Columns", _POINT + _CELLS),
    "trend_set": ("Columns", _TREND),
    "trend_cells": ("Columns", _TREND + _CELLS),
    # a color for a series with no formatting of its own, and a scatter series with a line
    "cells_color": (
        "Columns",
        _CELLS + "set color of interior object of series 1 of c to {255, 0, 0}\n",
    ),
    "scatter_line_set": ("Points", _LINE),
    "scatter_line_cells": ("Points", _LINE + _SCATTER),
}


def _records(chart: str, data: bytes) -> list[list[str]]:
    import xlio

    with xlio.open(io.BytesIO(data)) as book, zipfile.ZipFile(io.BytesIO(data)) as z:
        return [["part", chart, _one_line(z.read(c.part).decode())] for c in book["Data"].charts
                if c.frame is not None and c.frame.name == chart]  # fmt: skip


def mac() -> Path:
    """The Mac capture: ``tests/captures/chart_format.tsv``."""
    method = (
        "tests/files/xlcraft/chart_change_excel_mac.xlsx opened, one chart of sheet Data changed "
        "through AppleScript's object model, and an .xlsx copy saved"
    )
    now: list[str] = []  # the case under way

    def body(case: str) -> str:
        now[:] = [case]
        chart, statements = CASES[case]
        return f'set c to chart of chart object "{chart}" of worksheet "Data" of wb\n{statements}'

    return pivot_totals.mac_refreshes(
        SUITE, "capture/chart_format.py", list(CASES), lambda _: BOOK.read_bytes(),
        lambda _: None, method, lambda data: _records(CASES[now[0]][0], data), body=body,
    )  # fmt: skip


if __name__ == "__main__":
    cli.main(__doc__, {
        "mac": (mac, [], "run the capture in Excel for Mac"),
    })  # fmt: skip
