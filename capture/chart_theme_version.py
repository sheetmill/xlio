"""Insert > Chart's nine kinds over workbooks of each theme version: what the version changes.

    uv run python -m capture.chart_theme_version write JOB_ID OUT_DIR     # the Windows job
    uv run python -m capture.chart_theme_version read JOB_DIR RESULT_DIR  # windows/<suite>.tsv
    uv run python -m capture.chart_theme_version mac                      # <suite>.tsv

The base is ``capture/chart_template.py``'s for its suite ``chart_kinds`` (XlsxWriter's, whose
``workbook.xml`` says ``defaultThemeVersion="124226"``), given each version Excel's workbooks write
(``VERSIONS``: 124226, 153222, 164011, 166925, 202300) in ``workbookPr``, or none (``none``). Each
case inserts one of the nine kinds over that workbook as ``chart_template`` inserts it (its routes:
the Insert tab's key tips on Windows, the menu bar's Insert > Chart on the Mac, whose doughnut is
the Pie item's chart given the type). The ``stock_none_*`` cases, without the attribute, give the
workbook another theme: Excel's Aptos theme (``tests/files/excel/aptos_base.xlsx``'s), and each of
the two themes with the other's line styles (``a:fmtScheme/a:lnStyleLst``): which part of the
theme decides a stock chart's line width when no version is stated. Recorded per case as
``chart_template`` records. Nothing here drives Excel unless told to.
"""

from __future__ import annotations

import datetime
import io
import re
import zipfile
from pathlib import Path

from capture import apply_job, cli
from capture.chart_insert_axis import _aptos_theme
from capture.chart_template import _CHART, _MAC_AFTER, CASES, _charts, _close, _open, _run, records
from capture.chart_template import base as template_base
from capture.clear_ops import _one_line
from capture.edition import edition_line
from capture.excel import refuse_open_workbooks
from capture.paths import write_capture
from capture.probe import CAPTURES, CONTAINER, excel_version
from capture.text_entry import _quoted

SUITE = "chart_theme_version"
VERSIONS = ("124226", "153222", "164011", "166925", "202300", "none")
KINDS = ("barChart_col", "barChart_bar", "lineChart", "pieChart", "scatterChart", "areaChart",
         "doughnutChart", "radarChart", "stockChart")  # fmt: skip
THEMES = ("aptos", "old_aptos_lines", "aptos_old_lines")
_LINES = re.compile(rb"<a:lnStyleLst>.*?</a:lnStyleLst>", re.S)


def cases() -> dict[str, tuple[str, str, str]]:
    """Each case's kind (a ``chart_template`` case), version and theme (``old``: XlsxWriter's)."""
    out = {f"{kind}_{v}": (kind, v, "old") for v in VERSIONS for kind in KINDS}
    out.update({f"stockChart_none_{t}": ("stockChart", "none", t) for t in THEMES})
    return out


def _swapped(data: bytes, parts: dict[str, bytes]) -> bytes:
    out = io.BytesIO()
    with zipfile.ZipFile(io.BytesIO(data)) as z, zipfile.ZipFile(out, "w") as w:
        for info in z.infolist():
            w.writestr(info, parts.get(info.filename, z.read(info)),
                       compress_type=zipfile.ZIP_DEFLATED)  # fmt: skip
    return out.getvalue()


def base(version: str, theme: str = "old") -> bytes:
    """``chart_kinds``' base with ``version`` (``none``: no attribute) and ``theme``."""
    data = template_base("chart_kinds")
    with zipfile.ZipFile(io.BytesIO(data)) as z:
        book, old = z.read("xl/workbook.xml"), z.read("xl/theme/theme1.xml")
    held = b' defaultThemeVersion="124226"'
    if held not in book:
        raise SystemExit("XlsxWriter's workbook.xml no longer states 124226")
    book = book.replace(held, b"" if version == "none" else b' defaultThemeVersion="%s"'
                        % version.encode())  # fmt: skip
    aptos = _aptos_theme()
    old_lines, aptos_lines = _LINES.search(old)[0], _LINES.search(aptos)[0]  # type: ignore[index]
    themes = {
        "old": old,
        "aptos": aptos,
        "old_aptos_lines": old.replace(old_lines, aptos_lines),
        "aptos_old_lines": aptos.replace(aptos_lines, old_lines),
    }
    return _swapped(data, {"xl/workbook.xml": book, "xl/theme/theme1.xml": themes[theme]})


def _steps() -> dict[str, list[dict[str, object]]]:
    return {
        case: [{"op": "press_keys", "sheet": "Data", "select": CASES[kind][0],
                "keys": [{"key": "alt"}, "N", *CASES[kind][1], {"wait": 1}]}]
        for case, (kind, _, _) in cases().items()
    }  # fmt: skip


def windows_write(job_id: str, out: Path) -> Path:
    """The Windows job's folder."""
    purpose = f"{SUITE}: Insert > Chart's nine kinds over workbooks of each theme version"
    folder = out / f"{job_id}.bases"
    folder.mkdir(parents=True, exist_ok=True)
    bases = {}
    for case, (_, version, theme) in cases().items():
        path = folder / f"base_{version}_{theme}.xlsx"
        if not path.exists():
            path.write_bytes(base(version, theme))
        bases[case] = path
    return apply_job.write(job_id, out, purpose, _steps(), bases)


def windows_read(job: Path, result: Path) -> Path:
    """``tests/captures/windows/chart_theme_version.tsv`` and its job."""
    method = [
        "method: the job beside this file opens a copy of the case's base",
        "  (capture/chart_theme_version.py), selects a range and inserts a chart by the Insert",
        "  tab's key tips (press_keys), and saves an .xlsx copy",
    ]
    return apply_job.read(SUITE, "capture/chart_theme_version.py", method, job, result, _steps(),
                          records, refusals=True)  # fmt: skip


def mac() -> Path:
    """The Mac capture: ``tests/captures/chart_theme_version.tsv``."""
    refuse_open_workbooks()
    CONTAINER.mkdir(parents=True, exist_ok=True)
    lines = []
    for k, (case, (kind, version, theme)) in enumerate(cases().items()):
        cells, _, item = CASES[kind]
        src = CONTAINER / f"xlio_{SUITE}_in{k}.xlsx"
        out = CONTAINER / f"xlio_{SUITE}_out{k}.xlsx"
        src.write_bytes(base(version, theme))
        out.unlink(missing_ok=True)
        try:
            _open(src, cells)
            _run('tell application "System Events" to tell process "Microsoft Excel"\n'
                 f"click menu item {_quoted(item)} of {_CHART}\nend tell\ndelay 2")  # fmt: skip
            way = "menu"
            if not _charts():  # a gallery: its first item
                _run('tell application "System Events" to key code 36\ndelay 2')
                way = "menu, Return"
            if kind in _MAC_AFTER:
                _run('tell application "Microsoft Excel"\nset c to chart of chart object 1 of '
                     f"active sheet\n{_MAC_AFTER[kind]}end tell\ndelay 1")  # fmt: skip
                way += ", " + _MAC_AFTER[kind].strip()
            _run(
                'tell application "Microsoft Excel" to save workbook as active workbook '
                f"filename {_quoted(str(out))} file format workbook normal file format"
            )
            lines.append("\t".join([case, "route", "", way]))
            lines += ["\t".join([case, *r]) for r in records(out.read_bytes())]
        except RuntimeError as e:
            lines.append("\t".join([case, "refused", "", _one_line(str(e))[:300]]))
        finally:
            _close(src, out)
            src.unlink(missing_ok=True)
            out.unlink(missing_ok=True)
    method = (
        "the case's base (capture/chart_theme_version.py) opened, a range selected and a chart "
        "inserted by the menu bar's Insert > Chart through System Events, its gallery's first "
        "item by Return where it opens one, and an .xlsx copy saved"
    )
    head = [f"# suite: {SUITE} (capture/chart_theme_version.py mac); "
            f"Excel {excel_version()} for Mac, en_US",
            edition_line(), f"# captured: {datetime.date.today()}; method: {method}",
            "case\tkind\tindex\txml"]  # fmt: skip
    path = CAPTURES / f"{SUITE}.tsv"
    write_capture(path, head + lines)
    return path


if __name__ == "__main__":
    cli.main(__doc__, {
        "write": (windows_write, ["job_id", "out:path"], "write the Windows job's folder"),
        "read": (windows_read, ["job:path", "result:path"], "read the Windows job's result"),
        "mac": (mac, [], "run the capture in Excel for Mac"),
    })  # fmt: skip
