"""What a text entered into a cell makes of the number format the cell has already.

    uv run python -m capture.text_over cases REGION                   # list the inputs
    uv run python -m capture.text_over write ROUTE REGION JOB_ID OUT_DIR  # a Windows job
    uv run python -m capture.text_over read ROUTE REGION JOB_DIR RESULT_DIR
    uv run python -m capture.text_over mac REGION [ROUTE...]    # on the Mac, both or these

Each text of :data:`TEXTS` (numbers, percentages, amounts of money, times, dates) entered into a
cell of each format of :data:`FORMATS`: built-in and custom dates, times, numbers, percentages
and currencies. Routes ``keys`` and ``paste``, the regions ``en`` and ``de``, the workbook, its
saved copy and the columns are those of ``capture/text_region.py``. The Windows job of ``de``
names its region (the job format, version 1, "Regional settings":
https://github.com/sheetmill/sheetmill/blob/ca2257405f8ae08b75033d49800a7e548956a1d3/docs/capture-jobs.md).
Results:
``over_<route>_<region>.tsv``, in ``tests/captures/`` and its ``windows/``.
"""

from __future__ import annotations

import datetime
import hashlib
import json
import os
import sys
import time
from pathlib import Path

from capture import cli
from capture.chart_theme_version import regional_settings
from capture.csv_job import REQUIRES
from capture.edition import edition_line
from capture.excel import refuse_open_workbooks
from capture.paths import write_capture
from capture.probe import CAPTURES, CONTAINER, excel_version
from capture.text_entry import Input, escape
from capture.text_region import REGIONS, SAVED, entry_lines, entry_steps, mac_entries

FORMATS = {
    "date": "m/d/yyyy", "date_name": "d-mmm-yy", "time": "h:mm", "date_time": "m/d/yyyy h:mm",
    "own_date": "yyyy-mm-dd", "own_date_name": "dddd, mmmm d", "own_date_tag": "[$-409]d-mmm-yy;@",
    "own_time": "hh:mm", "number": "#,##0.00", "own_number": "0.000", "percent": "0%",
    "percent_cents": "0.00%", "own_percent": "0.0%", "own_percent_signs": "0%;[Red]-0%",
    "own_currency": "[$€-2] #,##0", "fraction": "# ?/?",
}  # fmt: skip
TARGETS: dict[str, tuple[str, str | None]] = {
    name: (chr(65 + k), code) for k, (name, code) in enumerate(FORMATS.items())
}
TEXTS = {
    "en": ["1.5", "-1.5", "1,234", "1.5E3", "1 1/2", "5%", "12.5%", "-5%", "$5", "$5.50", "-$5",
           "($5)", "$1,234", "€5", "5 €", "13:45", "1:45 PM", "13:45:30", "13:45:30.5",
           "1/2/2026", "1/2", "2-Jan-2026", "Jan-26", "1/2/2026 13:45", "abc"],
    "de": ["1,5", "-1,5", "1.234", "1,5E3", "1 1/2", "5%", "12,5%", "-5%", "5 €", "5,50 €", "-5 €",
           "(5 €)", "1.234 €", "€5", "$5", "13:45", "1:45 PM", "13:45:30", "2.1.2026", "2.1.",
           "2-Jan-2026", "Jan-26", "2.1.2026 13:45", "abc"],
}  # fmt: skip
ROUTES = ("keys", "paste")


def inputs(region: str) -> list[Input]:
    """Every text over every format, each in a row of its own."""
    pairs = [(target, text) for target in FORMATS for text in TEXTS[region]]
    return [
        Input(f"o{k:03d}", target, text, f"{TARGETS[target][0]}{2 + 2 * k}")
        for k, (target, text) in enumerate(pairs)
    ]


def suite(route: str, region: str) -> str:
    if route not in ROUTES or region not in TEXTS:
        sys.exit(f"the routes are {ROUTES}, the regions {tuple(TEXTS)}")
    return f"over_{route}_{region}"


def write(route: str, region: str, job_id: str, out: Path) -> Path:
    """A Windows job's folder."""
    job = {
        "schema": 1,
        "job_id": job_id,
        "package": "xlio",
        "purpose": f"texts entered over number formats: route {route}, region {region}",
        "requires": REQUIRES,
        "limits": {"job_seconds": 3000, "step_seconds": 300},
        "audit": False,
        **REGIONS[region],
        "workbooks": [{"steps": entry_steps(route, suite(route, region), inputs(region), TARGETS)}],
    }
    folder = out / job_id
    (folder / "files").mkdir(parents=True)
    text = json.dumps(job, indent=1, ensure_ascii=False)
    (folder / "job.json").write_text(text + "\n", encoding="utf-8")
    return folder


def _write(name: str, folder: Path, head: list[str], lines: list[str]) -> Path:
    out = folder / f"{name}.tsv"
    write_capture(out, [*head, "\t".join(["key", "target", "input", *SAVED]), *lines])
    return out


def read(route: str, region: str, job: Path, result: Path) -> Path:
    """``tests/captures/windows/over_<route>_<region>.tsv`` and its job."""
    outcome = json.loads((result / "result.json").read_text(encoding="utf-8"))
    if outcome.get("status") != "ok":
        sys.exit(f"the job did not end ok: {outcome.get('status')!r}")
    header = outcome["header"]
    if header["manifest_sha256"] != hashlib.sha256((job / "job.json").read_bytes()).hexdigest():
        sys.exit("the result's manifest_sha256 is not this job's manifest")
    text = json.dumps(header, indent=1, sort_keys=True, ensure_ascii=False)
    out = _write(suite(route, region), CAPTURES / "windows", [
        f"# suite: {suite(route, region)}",
        "# generator: capture/text_over.py",
        "# method: the job beside this file, under the region it names; the saved .xlsx copy read",
        "#   for what it stores (a currency format's code is en-US's layout in a job's copy)",
        "# header (the job's result, copied whole):",
        *("#   " + line for line in text.splitlines()),
    ], entry_lines(outcome, result, suite(route, region), inputs(region)))  # fmt: skip
    out.with_suffix(".job.json").write_bytes((job / "job.json").read_bytes())
    return out


def mac(region: str, routes: str) -> None:
    """The routes (both when none is named) in Excel for Mac, already started under ``region``."""
    if not os.environ.get("CAPTURE_LOCALE"):
        sys.exit("the settings are given in CAPTURE_LOCALE")
    refuse_open_workbooks()
    version, edition = excel_version(), edition_line()
    CONTAINER.mkdir(parents=True, exist_ok=True)
    for route in routes.split() or ROUTES:
        started, name = time.monotonic(), suite(route, region)
        lines = mac_entries(route, name, inputs(region), TARGETS)
        out = _write(name, CAPTURES, [
            f"# suite: {name} (capture/text_over.py mac {region}); Excel {version} for Mac",
            edition,
            "# locale (the regional settings Excel ran under, as given in CAPTURE_LOCALE): "
            + regional_settings(),
            f"# captured: {datetime.date.today()}; method: route {route} in Excel for Mac in "
            f"{time.monotonic() - started:.0f} s, the saved .xlsx copy read for what it stores",
        ], lines)  # fmt: skip
        print(out.name, len(lines), flush=True)


def cases(region: str) -> None:
    for item in inputs(region):
        print(item.key, item.target, item.ref, escape(item.text), sep="\t")
    print(f"{len(inputs(region))} inputs")


if __name__ == "__main__":
    cli.main(__doc__, {
        "cases": (cases, ["region=en|de"], "list the inputs"),
        "write": (write, ["route=keys|paste", "region=en|de", "job_id", "out:path"],
                  "write a route's Windows job"),
        "read": (read, ["route=keys|paste", "region=en|de", "job:path", "result:path"],
                 "read a route's result"),
        "mac": (mac, ["region=en|de", "routes*"], "run the routes in Excel for Mac"),
    })  # fmt: skip
