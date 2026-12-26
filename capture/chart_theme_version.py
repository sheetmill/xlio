"""Insert > Chart's nine kinds over workbooks of each theme version: what the version changes.

    uv run python -m capture.chart_theme_version write JOB_ID OUT_DIR     # the Windows job
    uv run python -m capture.chart_theme_version read JOB_DIR RESULT_DIR  # windows/<suite>.tsv
    uv run python -m capture.chart_theme_version mac                      # <suite>.tsv
    uv run python -m capture.chart_theme_version t2013_write JOB_ID OUT_DIR   # chart_theme_2013
    uv run python -m capture.chart_theme_version t2013_read JOB_DIR RESULT_DIR
    uv run python -m capture.chart_theme_version t2013_mac
    uv run python -m capture.chart_theme_version lines_write JOB_ID OUT_DIR   # chart_theme_lines
    uv run python -m capture.chart_theme_version lines_read JOB_DIR RESULT_DIR
    uv run python -m capture.chart_theme_version lines_mac

The base is ``capture/chart_template.py``'s for its suite ``chart_kinds`` (XlsxWriter's, whose
``workbook.xml`` says ``defaultThemeVersion="124226"``), given each version Excel's workbooks write
(``VERSIONS``: 124226, 153222, 164011, 166925, 202300) in ``workbookPr``, or none (``none``). Each
case inserts one of the nine kinds over that workbook as ``chart_template`` inserts it (its routes:
the Insert tab's key tips on Windows, the menu bar's Insert > Chart on the Mac, whose doughnut is
the Pie item's chart given the type). The ``stock_none_*`` cases, without the attribute, give the
workbook another theme: Excel's Aptos theme (``tests/files/excel/aptos_base.xlsx``'s), and each of
the two themes with the other's line styles (``a:fmtScheme/a:lnStyleLst``): which part of the
theme decides a stock chart's line width when no version is stated. Recorded per case as
``chart_template`` records. The suite ``chart_theme_2013`` inserts a stock and a scatter chart,
without a version, over the base given the "Office 2013 - 2022 Theme" that Excel for Mac ships
(``THEME_2013``, read from the installed application when the base is made; its SHA-256 is
recorded with each case, and nothing of it is kept here). The suite ``chart_theme_lines`` inserts
the stock chart, without a version, over ``chart_theme_version``'s four themes (XlsxWriter's, the
Aptos theme, and each with the other's line styles). In both, each case records its base's theme
measured: its SHA-256 and its line styles' three widths, numbers read from the part, not the
part. The Mac's header carries macOS's regional settings where whoever runs the script gives them
in ``CAPTURE_LOCALE`` (``regional_settings``), as the Windows header carries its run's locale.
Nothing here drives Excel unless told to.
"""

from __future__ import annotations

import datetime
import hashlib
import io
import json
import os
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
SUITE_2013 = "chart_theme_2013"
SUITE_LINES = "chart_theme_lines"
THEME_2013 = Path("/Applications/Microsoft Excel.app/Contents/Resources/Office Themes/"
                  "Office 2013 - 2022 Theme.thmx")  # fmt: skip
VERSIONS = ("124226", "153222", "164011", "166925", "202300", "none")
KINDS = ("barChart_col", "barChart_bar", "lineChart", "pieChart", "scatterChart", "areaChart",
         "doughnutChart", "radarChart", "stockChart")  # fmt: skip
THEMES = ("aptos", "old_aptos_lines", "aptos_old_lines")
_LINES = re.compile(rb"<a:lnStyleLst>.*?</a:lnStyleLst>", re.S)


def cases(suite: str = SUITE) -> dict[str, tuple[str, str, str]]:
    """Each case's kind (a ``chart_template`` case), version and theme (``old``: XlsxWriter's)."""
    if suite == SUITE_2013:
        return {f"{k}_none_office2013": (k, "none", "office2013")
                for k in ("stockChart", "scatterChart")}  # fmt: skip
    if suite == SUITE_LINES:
        return {f"stockChart_none_{t}": ("stockChart", "none", t) for t in ("old", *THEMES)}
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
        "office2013": theme_2013() if theme == "office2013" else b"",
        "old": old,
        "aptos": aptos,
        "old_aptos_lines": old.replace(old_lines, aptos_lines),
        "aptos_old_lines": aptos.replace(aptos_lines, old_lines),
    }
    return _swapped(data, {"xl/workbook.xml": book, "xl/theme/theme1.xml": themes[theme]})


def theme_2013() -> bytes:
    """The theme part of the "Office 2013 - 2022 Theme" Excel for Mac ships."""
    with zipfile.ZipFile(THEME_2013) as z:
        return z.read("theme/theme/theme1.xml")


def _steps(suite: str = SUITE) -> dict[str, list[dict[str, object]]]:
    return {
        case: [{"op": "press_keys", "sheet": "Data", "select": CASES[kind][0],
                "keys": [{"key": "alt"}, "N", *CASES[kind][1], {"wait": 1}]}]
        for case, (kind, _, _) in cases(suite).items()
    }  # fmt: skip


def windows_write(job_id: str, out: Path, suite: str = SUITE) -> Path:
    """The Windows job's folder."""
    purpose = f"{suite}: Insert > Chart over workbooks of each theme version or theme"
    folder = out / f"{job_id}.bases"
    folder.mkdir(parents=True, exist_ok=True)
    bases = {}
    for case, (_, version, theme) in cases(suite).items():
        path = folder / f"base_{version}_{theme}.xlsx"
        if not path.exists():
            path.write_bytes(base(version, theme))
        bases[case] = path
    return apply_job.write(job_id, out, purpose, _steps(suite), bases)


def regional_settings() -> str:
    """macOS's regional settings, as whoever runs the script gives them in ``CAPTURE_LOCALE``.

    The variable holds a JSON object of the Mac's settings as Foundation gives them to Excel, which
    a script in JavaScript (``osascript -l JavaScript``) can read before Excel starts:

    - ``name``: ``NSLocale.currentLocale``'s ``localeIdentifier``;
    - ``short_date``, ``medium_date``, ``long_date``, ``full_date``: the ``dateFormat`` of an
      ``NSDateFormatter`` with that ``dateStyle`` (1 to 4) and no time, in ICU's syntax, which
      ``pattern_syntax`` names;
    - ``decimal``, ``thousands``: an ``NSNumberFormatter``'s ``decimalSeparator`` and
      ``groupingSeparator``, its style decimal;
    - ``first_weekday``: ``NSCalendar.currentCalendar``'s, 1 for Sunday;
    - ``languages``: the user default ``AppleLanguages``;
    - ``overrides``: what System Settings writes over the locale's own, ``null`` where nothing:
      the defaults ``AppleICUDateFormatStrings`` (``date_formats``), ``AppleICUNumberSymbols``
      (``number_symbols``) and ``AppleFirstWeekday`` (``first_weekday``).

    A run under another region's settings has three more: ``region``, the one set for the run;
    ``regional_settings``, the defaults set beside it, by name; and ``excel``, what Excel itself
    answers to AppleScript's ``get international``, by the name of each value.

    The header copies the object without a ``time_zone`` field, which shows where the machine is
    and which no capture depends on; ``not given`` where the variable is not set.
    """
    given = os.environ.get("CAPTURE_LOCALE")
    if not given:
        return "not given"
    settings = json.loads(given)
    settings.pop("time_zone", None)
    return json.dumps(settings, sort_keys=True, ensure_ascii=False, separators=(",", ":"))


def theme_part(version: str, theme: str) -> bytes:
    """The theme part of the case's base."""
    with zipfile.ZipFile(io.BytesIO(base(version, theme))) as z:
        return z.read("xl/theme/theme1.xml")


def _theme_row(case: str, suite: str) -> list[list[str]]:
    """The base's theme, measured: its SHA-256 and its line styles' widths (``lnStyleLst``)."""
    if suite == SUITE:
        return []
    _, version, theme = cases(suite)[case]
    part = theme_part(version, theme)
    lines = _LINES.search(part)
    widths = re.findall(rb'<a:ln\b[^>]*?\bw="(\d+)"', lines[0]) if lines else []
    return [["theme", "sha256", hashlib.sha256(part).hexdigest()],
            ["theme", "lnStyleLst", " ".join(w.decode() for w in widths)]]  # fmt: skip


def windows_read(job: Path, result: Path, suite: str = SUITE) -> Path:
    """``tests/captures/windows/<suite>.tsv`` and its job."""
    method = [
        "method: the job beside this file opens a copy of the case's base",
        "  (capture/chart_theme_version.py), selects a range and inserts a chart by the Insert",
        "  tab's key tips (press_keys), and saves an .xlsx copy",
    ]
    return apply_job.read(suite, "capture/chart_theme_version.py", method, job, result,
                          _steps(suite), records, refusals=True,
                          case_records=lambda c, d: _theme_row(c, suite) + records(d))  # fmt: skip


def mac(suite: str = SUITE) -> Path:
    """The Mac capture: ``tests/captures/<suite>.tsv``."""
    refuse_open_workbooks()
    CONTAINER.mkdir(parents=True, exist_ok=True)
    lines = []
    for k, (case, (kind, version, theme)) in enumerate(cases(suite).items()):
        cells, _, item = CASES[kind]
        src = CONTAINER / f"xlio_{suite}_in{k}.xlsx"
        out = CONTAINER / f"xlio_{suite}_out{k}.xlsx"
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
            rows = _theme_row(case, suite) + records(out.read_bytes())
            lines += ["\t".join([case, *r]) for r in rows]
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
    action = {SUITE: "mac", SUITE_2013: "t2013_mac"}.get(suite, "lines_mac")
    locale = regional_settings()
    head = [f"# suite: {suite} (capture/chart_theme_version.py {action}); "
            f"Excel {excel_version()} for Mac, en_US",
            edition_line(), f"# captured: {datetime.date.today()}; method: {method}",
            f"# locale (macOS's regional settings, as given in CAPTURE_LOCALE): {locale}",
            "case\tkind\tindex\txml"]  # fmt: skip
    path = CAPTURES / f"{suite}.tsv"
    write_capture(path, head + lines)
    return path


if __name__ == "__main__":
    cli.main(__doc__, {
        "write": (windows_write, ["job_id", "out:path"], "write the Windows job's folder"),
        "read": (windows_read, ["job:path", "result:path"], "read the Windows job's result"),
        "mac": (mac, [], "run the capture in Excel for Mac"),
        "t2013_write": (lambda j, o: windows_write(j, o, SUITE_2013), ["job_id", "out:path"],
                        "the 2013 theme's Windows job"),
        "t2013_read": (lambda j, r: windows_read(j, r, SUITE_2013), ["job:path", "result:path"],
                       "read the 2013 theme's result"),
        "t2013_mac": (lambda: mac(SUITE_2013), [], "the 2013 theme on the Mac"),
        "lines_write": (lambda j, o: windows_write(j, o, SUITE_LINES), ["job_id", "out:path"],
                        "the themes' line styles' Windows job"),
        "lines_read": (lambda j, r: windows_read(j, r, SUITE_LINES), ["job:path", "result:path"],
                       "read the themes' line styles' result"),
        "lines_mac": (lambda: mac(SUITE_LINES), [], "the themes' line styles on the Mac"),
    })  # fmt: skip
