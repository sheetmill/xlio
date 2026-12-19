"""What Excel leaves of a series' own formatting: its fill set back, or other cells given.

    uv run python -m capture.chart_format mac                   # tests/captures/chart_format.tsv
    uv run python -m capture.chart_format write JOB_ID OUT_DIR  # the Windows job
    uv run python -m capture.chart_format read JOB_DIR RESULT   # windows/chart_format.tsv

Each case (``CASES``) opens ``tests/files/drawings/chart_change_excel_mac.xlsx`` (a workbook Excel
for Mac saved, its charts formatted and without style parts), changes one chart of sheet ``Data``
through AppleScript's object model and saves a copy. Automatic fill is ``color index automatic``
of the series' interior; ``outlined`` first gives the series an outline. Other cells are a new
formula over cells the series shared nothing with: for a column, a line, a scatter and a pie
series, and for a series given markers, data labels, a point of its own or a trendline first.
``<case>_set`` makes the first change alone. Recorded: the changed chart's part, whole. On Windows
(``WINDOWS``) the same workbook, its chart as the Mac left it where a case starts from a ``_set``
one, changed by keys: the chart selected, a series by Format > Chart Elements; its fill by Format
Selection's pane (Fill > Automatic) or the Shape Fill menu (``menu_color`` a color, ``menu_auto``
the menu's own Automatic); Reset to Match Style (``reset``); other cells by Select Data > Edit.
Nothing here drives Excel unless told to.
"""

from __future__ import annotations

import io
import zipfile
from pathlib import Path

from capture import apply_job, cli, pivot_totals
from capture.pivot_load import _one_line
from capture.probe import CAPTURES

SUITE = "chart_format"
BOOK = (Path(__file__).resolve().parent.parent / "tests" / "files" / "drawings"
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
        "tests/files/drawings/chart_change_excel_mac.xlsx opened, one chart of sheet Data changed "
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


_W = {"wait": 1}
_PLACES = ("Columns", "Lines", "Points", "Share", "Bare", "Fixed", "Auto", "Bars")
_TAB = [{"key": "alt"}, _W, "J", _W, "A", _W]  # the Format tab


def _times(key: str, count: int) -> list[object]:
    return [x for _ in range(count) for x in ({"key": key}, _W)]


# a column chart's first series, the eighth of its elements
_SERIES = [*_TAB, "E", _W, *_times("down", 8), {"key": "enter"}, _W]
_FILL = [*_TAB, "SF", {"wait": 2}]


def _pane_auto(opened: bool) -> list[object]:
    """Format Selection's pane: Fill & Line, Fill, from Solid fill down to Automatic.

    Excel keeps the Fill section open from one workbook to the next (``opened``).
    """
    section: list[object] = [] if opened else [{"key": "enter"}, _W]
    return [*_SERIES, *_TAB, "M", {"wait": 2}, *_times("tab", 2), *_times("left", 2),
            {"key": "enter"}, _W, *_times("tab", 1), *section, *_times("tab", 1),
            {"picture": "pane"}, *_times("down", 4), {"picture": "auto"},
            {"key": "escape"}]  # fmt: skip


def _edit(*fields: tuple[str, str]) -> list[object]:
    """Select Data > Edit, each field by its letter given a reference."""
    keys: list[object] = [{"key": "alt"}, _W, "JC", _W, "E", {"wait": 2},
                          {"chord": ["alt", "e"]}, {"wait": 2}]  # fmt: skip
    for letter, text in fields:
        keys += [{"chord": ["alt", letter]}, _W, text, _W]
    # the focus is back on Edit: the series' list takes it, so that Enter is OK
    return [*keys, {"picture": "edit"}, {"key": "enter"}, _W, {"chord": ["alt", "s"]}, _W,
            {"picture": "data"}, {"key": "enter"}, _W]  # fmt: skip


_VALUES = _edit(("v", "=Data!$D$2:$D$8"))
_XY = _edit(("y", "=Data!$D$2:$D$5"))
# case: the Mac's case whose chart it starts from (none: the workbook's), the chart and the keys
WINDOWS: dict[str, tuple[str | None, str, list[object]]] = {
    "none": (None, "Columns", []),
    "auto": (None, "Columns", _pane_auto(False)),
    "outlined_auto": ("outlined_set", "Columns", _pane_auto(True)),
    "menu_color": (None, "Columns", [*_SERIES, *_FILL, *_times("down", 3), {"key": "enter"}]),
    "menu_auto": (None, "Columns", [*_SERIES, *_FILL, "A", _W]),
    "reset": (None, "Columns", [*_SERIES, *_TAB, "V", _W]),
    "series_cells": (None, "Columns", _VALUES),
    "cells_color": ("outlined_cells", "Columns",
                    [*_SERIES, *_FILL, *_times("down", 3), {"key": "enter"}]),
    "outlined_cells": ("outlined_set", "Columns", _VALUES),
    "line_cells": (None, "Lines", _VALUES),
    "scatter_cells": (None, "Points", _XY),
    "scatter_line_cells": ("scatter_line_set", "Points", _XY),
    "pie_cells": (None, "Share", _VALUES),
    "markers_cells": ("markers_set", "Lines", _VALUES),
    "labels_cells": (None, "Fixed", _VALUES),
    "point_cells": ("point_set", "Columns", _VALUES),
    "trend_cells": ("trend_set", "Columns", _VALUES),
}  # fmt: skip


def _base(case: str) -> bytes:
    """The workbook, its chart as the Mac left it in the case this one starts from."""
    import xlio
    import xlio.edit

    start, name, _ = WINDOWS[case]
    if start is None:
        return BOOK.read_bytes()
    (xml,) = [row[3] for line in (CAPTURES / f"{SUITE}.tsv").read_text("utf-8")
              .split("\n") if (row := line.split("\t"))[:2] == [start, "part"]]  # fmt: skip
    with xlio.open(BOOK) as book:
        (part,) = [c.part for c in book["Data"].charts
                   if c.frame is not None and c.frame.name == name]  # fmt: skip
    out = io.BytesIO()
    with xlio.edit.open(BOOK) as package:
        package.set(part, xml.replace("\\r\\n", "\r\n").encode())
        package.save_to(out)
    return out.getvalue()


def _steps() -> dict[str, list[dict[str, object]]]:
    """The chart selected (the sheet's first object, then Tab), and the case's keys."""
    return {
        case: [{"op": "press_keys", "sheet": "Data", "select": "A20",
                "keys": [{"chord": ["ctrl", "alt", "5"]}, _W, *_times("tab", _PLACES.index(name)),
                         *keys, _W, {"picture": "after"}, {"key": "escape"}]}] if keys else []
        for case, (_, name, keys) in WINDOWS.items()
    }  # fmt: skip


def windows_write(job_id: str, out: Path) -> Path:
    """The Windows job's folder."""
    purpose = f"{SUITE}: set a chart series' fill back or give it other cells, and save a copy"
    folder = out / f"{job_id}.bases"
    folder.mkdir(parents=True, exist_ok=True)
    paths = {}
    for case in WINDOWS:
        paths[case] = folder / f"{case}.xlsx"
        paths[case].write_bytes(_base(case))
    return apply_job.write(job_id, out, purpose, _steps(), paths)


def windows_read(job: Path, result: Path) -> Path:
    """``tests/captures/windows/chart_format.tsv`` and its job."""
    method = [
        "method: the job beside this file opens tests/files/drawings/chart_change_excel_mac.xlsx,",
        "  the chart as tests/captures/chart_format.tsv records it where a case starts from one,",
        "  changes one chart by keys (capture/chart_format.py), and saves an .xlsx copy",
    ]
    return apply_job.read(
        SUITE, "capture/chart_format.py", method, job, result, _steps(), lambda _: [],
        case_records=lambda case, data: _records(WINDOWS[case][1], data), refusals=True,
    )  # fmt: skip


if __name__ == "__main__":
    cli.main(__doc__, {
        "write": (windows_write, ["job_id", "out:path"], "write the Windows job's folder"),
        "read": (windows_read, ["job:path", "result:path"], "read the Windows job's result"),
        "mac": (mac, [], "run the capture in Excel for Mac"),
    })  # fmt: skip
