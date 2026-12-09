"""What Excel writes refreshing two pivot tables that share one cache.

    uv run python -m capture.pivot_shared write JOB_ID OUT_DIR     # the Windows job's folder
    uv run python -m capture.pivot_shared read JOB_DIR RESULT_DIR  # windows/pivot_shared.tsv
    uv run python -m capture.pivot_shared mac                      # pivot_shared.tsv

The base is the table Excel built in capture ``pivot_refresh``, case ``basic``
(``tests/files/pivot_refresh/basic.before.xlsx``), with a second table ``PT2`` at ``Pivot!H3``
(Product on the rows, the sum of Units) on the same cache: made by ``xlio.edit``'s
``add_pivot_table`` with its own cache, then pointed at the first table's (its relationship and
``cacheId``), its own cache removed. ``Next`` is copied over ``Data`` and ``PT`` refreshed, which
refreshes its cache and so both tables, as in ``capture/pivot_totals.py``: on Windows by the
job's ``copy_range`` and ``refresh_pivot``, operations listed at
https://github.com/sheetmill/sheetmill/blob/3b92c772590905bd98f84481257353b149fd211a/docs/capture-jobs.md,
on the Mac through AppleScript, and an ``.xlsx`` copy saved. Recorded: every pivot part, by its
name, and sheet ``Pivot``'s cells, as ``capture/pivot_refresh.py`` records them.
"""

from __future__ import annotations

import io
import re
import zipfile
from pathlib import Path

from capture import apply_job, cli, pivot_refresh, pivot_totals
from capture.clear_ops import _one_line
from capture.pivot_load import anonymous

SUITE = "pivot_shared"
FILES = pivot_refresh.FILES
REF = pivot_refresh._ref(pivot_refresh.BASIC)
CASES = ("shared",)


def base() -> bytes:
    """``basic``'s table and a second one on its cache."""
    import xlio
    import xlio.edit
    from xlio.edit import PivotRefresh

    before = FILES / "basic.before.xlsx"
    with xlio.open(before) as book:
        (table,) = book["Pivot"].pivot_tables
        cache = table.cache
        records = list(cache.records())
    names = [f.name for f in cache.fields]
    source = {n: [r[k] for r in records] for k, n in enumerate(names)}
    products = cache.fields[1].items
    order = sorted(range(len(products)), key=lambda k: str(products[k]))
    items = [xlio.PivotItem("data", k, products[k]) for k in order]
    sums = [sum(u for p, u in zip(source["Product"], source["Units"], strict=True)
                if p == products[k]) for k in order]  # fmt: skip
    refresh = PivotRefresh(
        source=source, items={"Product": items}, shared_items={"Product": products},
        row_lines=[*[xlio.PivotLine("data", 0, (i,)) for i in range(len(order))],
                   xlio.PivotLine("grand", 0, ())],
        column_lines=[xlio.PivotLine("grand", 0, ())],
        values={**{(i, 0, 0): float(v) for i, v in enumerate(sums)},
                (len(order), 0, 0): float(sum(sums))},
        refreshed_by="user",
    )  # fmt: skip
    out = io.BytesIO()
    with xlio.edit.open(before) as package:
        package.sheet("Pivot").add_pivot_table(
            f"Data!{REF}", refresh, row=3, column=8, rows=["Product"],
            values=[("Units", "sum")], name="PT2",
        )  # fmt: skip
        package.save_to(out)
    return _onto_first_cache(out.getvalue())


def _onto_first_cache(data: bytes) -> bytes:
    """The second table pointed at the first table's cache, its own cache removed."""
    src = zipfile.ZipFile(io.BytesIO(data))
    book = src.read("xl/workbook.xml")
    ids = re.findall(rb'<pivotCache cacheId="(\d+)" r:id="([^"]+)"/>', book)
    (first_id, _), (second_id, second_rid) = ids
    drop = {"xl/pivotCache/pivotCacheDefinition2.xml", "xl/pivotCache/pivotCacheRecords2.xml",
            "xl/pivotCache/_rels/pivotCacheDefinition2.xml.rels"}  # fmt: skip
    out = io.BytesIO()
    with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as dst:
        for info in src.infolist():
            if info.filename in drop:
                continue
            part = src.read(info)
            if info.filename == "xl/workbook.xml":
                part = re.sub(rb'<pivotCache cacheId="%s" r:id="%s"/>' % (second_id, second_rid),
                              b"", part)  # fmt: skip
            elif info.filename == "xl/_rels/workbook.xml.rels":
                part = re.sub(rb'<Relationship Id="%s"[^>]*/>' % second_rid, b"", part)
            elif info.filename == "[Content_Types].xml":
                part = re.sub(rb'<Override PartName="/xl/pivotCache/pivotCache\w+2\.xml"[^>]*/>',
                              b"", part)  # fmt: skip
            elif info.filename == "xl/pivotTables/pivotTable2.xml":
                part = part.replace(b'cacheId="%s"' % second_id, b'cacheId="%s"' % first_id, 1)
            elif info.filename == "xl/pivotTables/_rels/pivotTable2.xml.rels":
                part = part.replace(b"pivotCacheDefinition2.xml", b"pivotCacheDefinition1.xml")
            dst.writestr(info, part)
    return out.getvalue()


def records(data: bytes) -> list[list[str]]:
    """Every pivot part by its name, and sheet ``Pivot``'s cells."""
    out = []
    with zipfile.ZipFile(io.BytesIO(anonymous(data))) as z:
        for name in sorted(z.namelist()):
            if name.startswith(("xl/pivotCache/", "xl/pivotTables/")) and not name.endswith(
                ".rels"
            ):
                text = re.sub(
                    r'\brefreshedDate="[^"]*"', 'refreshedDate="*"', z.read(name).decode()
                )
                out.append(["part", name, _one_line(text)])
    return out + [r for r in pivot_refresh.records(data) if r[0] == "cell"]


def bases(folder: Path) -> dict[str, Path]:
    folder.mkdir(parents=True, exist_ok=True)
    path = folder / "pivot_shared.xlsx"
    path.write_bytes(base())
    return {"shared": path}


def _steps() -> dict[str, list[dict[str, object]]]:
    return {"shared": [
        {"op": "copy_range", "range": f"Next!{REF}", "destination": "Data!A1"},
        {"op": "refresh_pivot", "pivot": "PT"},
    ]}  # fmt: skip


def windows_write(job_id: str, out: Path) -> Path:
    """The Windows job's folder."""
    purpose = (
        f"{SUITE}: open a workbook, copy a changed source over two pivot tables' shared source, "
        "refresh one of them and save an .xlsx copy"
    )
    return apply_job.write(job_id, out, purpose, _steps(), bases(out / f"{job_id}.bases"))


def windows_read(job: Path, result: Path) -> Path:
    """``tests/captures/windows/pivot_shared.tsv`` and its job."""
    method = [
        "method: the job beside this file opens a copy of the base (built by",
        "  capture/pivot_shared.py), copies a changed source over the pivots' source,",
        "  refreshes one pivot table (copy_range, refresh_pivot) and saves an .xlsx copy",
    ]
    return apply_job.read(SUITE, "capture/pivot_shared.py", method, job, result, _steps(), records)


def mac() -> Path:
    """The Mac capture: ``tests/captures/pivot_shared.tsv``."""
    method = (
        "the base (the copy kept from capture pivot_refresh's Windows job with a second pivot "
        "table on its cache) opened, the changed source copied over the pivots' source and one "
        "pivot table refreshed through AppleScript (copy range, refresh table), and an .xlsx "
        "copy saved"
    )
    return pivot_totals.mac_refreshes(SUITE, "capture/pivot_shared.py", list(CASES),
                                      lambda _: base(), lambda _: REF, method, records)  # fmt: skip


if __name__ == "__main__":
    cli.main(__doc__, {
        "write": (windows_write, ["job_id", "out:path"], "write the Windows job's folder"),
        "read": (windows_read, ["job:path", "result:path"], "read the Windows job's result"),
        "mac": (mac, [], "run the capture in Excel for Mac"),
    })  # fmt: skip
