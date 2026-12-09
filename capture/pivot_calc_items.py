"""What Excel writes refreshing pivot tables with calculated items.

    uv run python -m capture.pivot_calc_items cases XLRECALC             # the cases' workbooks
    uv run python -m capture.pivot_calc_items write JOB_ID OUT_DIR       # the Windows job
    uv run python -m capture.pivot_calc_items read JOB_DIR RESULT_DIR    # windows/<suite>.tsv
    uv run python -m capture.pivot_calc_items mac                        # <suite>.tsv

The cases of ``SHARED`` are xlrecalc's own, for its capture ``pivot_citem``
(https://github.com/sheetmill/xlrecalc/blob/main/capture/pivot_citem_probe.py, which says what each
holds): tables Excel for Windows built over 12 records, calculated items written into them in
Excel's form or added by Excel itself (``u_order*``, ``u_so*``, ``u_grp_*``), some with other
changes; ``cases`` writes them, from a checkout of xlrecalc, as
``tests/files/pivot_calc_items/<case>.xlsx``. The cases of ``OWN`` are tables kept for this
package's other captures with calculated items written in, their changed source copied over the
pivot's source: items coming and going, and slicers. ``numbers`` is a table over a field of numbers
the job builds and gives an item through the Insert Calculated Item dialog, kept stripped as
``tests/files/pivot_calc_items/numbers.xlsx``. Excel opens each,
refreshes ``PT`` and saves an ``.xlsx`` copy, on Windows by a job, on the Mac through AppleScript,
recorded as in ``capture/pivot_slicers.py``. A case Excel refuses to refresh is its refusal.
"""

from __future__ import annotations

import io
import re
import subprocess
import tempfile
import zipfile
from pathlib import Path
from xml.sax.saxutils import escape

from capture import apply_job, cli, pivot_refresh, pivot_slicer_states, pivot_slicers, pivot_totals
from capture.fixtures import strip
from capture.pivot_load import anonymous

SUITE = "pivot_calc_items"
FILES = Path(__file__).resolve().parent.parent / "tests" / "files" / SUITE
SHARED = (
    "u_rc", "u_rci", "u_q", "u_p1", "u_pm", "u_ops", "a_corner", "a_corner2", "a_chain", "a_hide",
    "a_page", "a_ri", "a_qnorm", "a_pos", "a_edit", "a_ren", "b_fn", "b_show", "b_rc", "b_ri2",
    "b_hidecalc", "b_hideW", "b_sort", "b_ren2", "b_fx", "b_err", "b_cnt", "s_row", "s_col",
    "s_item", "s_diff", "s_run", "s_rank", "s_parent", "s_index", "v_sort", "v_sort_rc", "v_rows",
    "c_outer", "c_calc", "c_min", "c_prod", "c_cnum", "c_off_plus", "c_off_abs", "c_off_minus",
    "c_cf", "c_cf_em", "c_cf_rc", "u_order1", "u_order2", "u_so1", "u_so2", "u_grp_after",
    "u_grp_before", "a_fn", "a_show", "a_avg", "a_axpage", "b_avg", "c_subfn",
)  # fmt: skip
_EW = ("Region", "EW", "Region[East]+Region[West]")
_BASIC = pivot_refresh.FILES / "basic.before.xlsx"
# case: its base, the calculated items (field, name, formula) in order, the changed source's range
OWN: dict[str, tuple[Path, list[tuple[str, str, str]], str]] = {
    # North gone and South new; a Product gone and one new, under an item of each field
    "both_fields": (_BASIC, [_EW, ("Product", "AB", "Product[Apple]*Product[Banana]")],
                    pivot_refresh._ref(pivot_refresh.BASIC)),
    "named_gone": (_BASIC, [("Region", "NW", "Region[North]+Region[West]")],
                   pivot_refresh._ref(pivot_refresh.BASIC)),
    "slicer": (pivot_slicers.FILES / "two_of_four.before.xlsx", [_EW], pivot_slicers.REF),
    "slicer_all": (pivot_slicers.FILES / "all.before.xlsx", [_EW], pivot_slicers.REF),
    "slicer_beside": (pivot_slicers.FILES / "off_axis_gone.before.xlsx", [_EW],
                      pivot_slicers.REF),
}  # fmt: skip
# A field of numbers given its item by Excel's own dialog, over a table the job builds
_NUMBERS = pivot_slicer_states.BUILT["numbers_gone"]
_NUMBERS_REF = pivot_slicer_states.ref("numbers_gone")
_DIALOG: dict[str, object] = {"op": "press_keys", "sheet": "Pivot", "select": "A5", "keys": [
    {"chord": ["alt", "q"]}, {"wait": 2}, "Calculated Item", {"wait": 4}, {"key": "down"},
    {"key": "down"}, {"key": "enter"}, {"wait": 3}, "Two", {"key": "tab"}, "=Key[1]+Key[2]",
    {"wait": 1}, {"key": "enter"}, {"wait": 2}, {"key": "enter"}, {"wait": 3}]}  # fmt: skip
CASES = (*SHARED, *OWN, "numbers")


def with_items(data: bytes, items: list[tuple[str, str, str]]) -> bytes:
    """The workbook's pivot table given calculated items, in the form Excel writes them."""
    with zipfile.ZipFile(io.BytesIO(data)) as z:
        parts = {n: z.read(n) for n in z.namelist()}
    cache_part = next(n for n in parts if re.match(r"xl/pivotCache/pivotCacheDef\w+\.xml$", n))
    table_part = next(n for n in parts if re.match(r"xl/pivotTables/pivotTable\w+\.xml$", n))
    cache, table = parts[cache_part].decode(), parts[table_part].decode()
    made = ""
    for field, name, formula in items:
        fields = list(re.finditer(r'<cacheField name="([^"]*)".*?</cacheField>', cache, re.S))
        k = [m[1] for m in fields].index(field)
        at = int(re.search(r'<sharedItems[^>]* count="(\d+)"', fields[k][0])[1])  # type: ignore[index]
        new = re.sub(r'(<sharedItems[^>]* count=)"\d+"', rf'\1"{at + 1}"', fields[k][0])
        new = new.replace("</sharedItems>", f'<s v="{name}" f="1"/></sharedItems>')
        cache = cache[: fields[k].start()] + new + cache[fields[k].end() :]
        axes = list(re.finditer(r"<pivotField\b[^>]*?(?:/>|>.*?</pivotField>)", table, re.S))
        count = int(re.search(r'<items count="(\d+)"', axes[k][0])[1])  # type: ignore[index]
        new = axes[k][0].replace(f'<items count="{count}"', f'<items count="{count + 1}"')
        new = new.replace('<item t="default"/>', f'<item f="1" x="{at}"/><item t="default"/>')
        table = table[: axes[k].start()] + new + table[axes[k].end() :]
        made += (
            f'<calculatedItem formula="{escape(formula)}"><pivotArea cacheIndex="1" '
            f'outline="0" fieldPosition="0"><references count="1"><reference field="{k}" '
            f'count="1"><x v="{at}"/></reference></references></pivotArea></calculatedItem>'
        )
    block = f'<calculatedItems count="{len(items)}">{made}</calculatedItems>'
    parts[cache_part] = cache.replace("</cacheFields>", "</cacheFields>" + block).encode()
    parts[table_part] = table.encode()
    out = io.BytesIO()
    with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as z:
        for n, body in parts.items():
            z.writestr(n, body)
    return out.getvalue()


def before(case: str) -> bytes:
    """The workbook the refresh starts from."""
    if case in OWN:
        path, items, _ = OWN[case]
        return with_items(path.read_bytes(), items)
    return (FILES / f"{case}.xlsx").read_bytes()


def ref(case: str) -> str | None:
    """The changed source's range on sheet ``Next``, or ``None``: the source is changed as is."""
    return _NUMBERS_REF if case == "numbers" else OWN[case][2] if case in OWN else None


def _without_author(data: bytes) -> bytes:
    """The package without the placeholder its properties name as the author."""
    out = io.BytesIO()
    with zipfile.ZipFile(io.BytesIO(data)) as src, zipfile.ZipFile(out, "w") as dst:
        for info in src.infolist():
            body = re.sub(rb"(<dc:creator>)[^<]*(</dc:creator>)", rb"\1\2", src.read(info))
            dst.writestr(info, body, compress_type=zipfile.ZIP_DEFLATED)
    return out.getvalue()


def cases(xlrecalc: Path) -> None:
    """``SHARED``'s workbooks, written from a checkout of xlrecalc, stripped."""
    FILES.mkdir(parents=True, exist_ok=True)
    with tempfile.TemporaryDirectory() as folder:
        code = (
            "import sys; from pathlib import Path\n"
            "from capture.pivot_citem_probe import case_file\n"
            "for c in sys.argv[2:]: case_file(c, Path(sys.argv[1]) / f'{c}.xlsx')"
        )
        subprocess.run(["uv", "run", "python", "-c", code, folder, *SHARED], cwd=xlrecalc,
                       check=True)  # fmt: skip
        for case in SHARED:
            data = (Path(folder) / f"{case}.xlsx").read_bytes()
            (FILES / f"{case}.xlsx").write_bytes(_without_author(strip(anonymous(data))))


def _steps() -> dict[str, list[dict[str, object]]]:
    out: dict[str, list[dict[str, object]]] = {}
    for case in CASES:
        changed = ref(case)
        steps: list[dict[str, object]] = []
        if case == "numbers":
            steps = [
                {"op": "pivot_table", "source": f"Data!{changed}", "destination": "Pivot!A3",
                 "name": "PT", "rows": ["Key"], "values": [{"field": "One", "function": "sum"}]},
                _DIALOG,
                {"op": "save_as", "name": "numbers.before.xlsx", "format": "xlsx"},
            ]  # fmt: skip
        if changed is not None:
            steps += [{"op": "copy_range", "range": f"Next!{changed}", "destination": "Data!A1"}]
        out[case] = [*steps, {"op": "refresh_pivot", "pivot": "PT"}]
    return out


def windows_write(job_id: str, out: Path) -> Path:
    """The Windows job's folder."""
    purpose = (
        f"{SUITE}: open a workbook whose pivot table has calculated items, refresh the pivot "
        "table, in some cases after copying a changed source over its source, and save an .xlsx "
        "copy"
    )
    folder = out / f"{job_id}.bases"
    folder.mkdir(parents=True)
    bases = {case: folder / f"{case}.xlsx" for case in CASES}
    for case, path in bases.items():
        if case == "numbers":
            pivot_refresh._book(path, _NUMBERS)
        else:
            path.write_bytes(before(case))
    return apply_job.write(job_id, out, purpose, _steps(), bases)


def windows_read(job: Path, result: Path) -> Path:
    """``tests/captures/windows/pivot_calc_items.tsv`` and its job."""
    built = (result / "artifacts" / "numbers.before.xlsx").read_bytes()
    (FILES / "numbers.xlsx").write_bytes(strip(anonymous(built)))
    method = [
        "method: the job beside this file opens a copy of each case's workbook (capture/",
        "  pivot_calc_items.py), in some copies the changed source over the pivot's source,",
        "  refreshes the pivot table (copy_range, refresh_pivot) and saves an .xlsx copy",
    ]
    return apply_job.read(SUITE, "capture/pivot_calc_items.py", method, job, result, _steps(),
                          pivot_slicers.records)  # fmt: skip


def mac() -> Path:
    """The Mac capture: ``tests/captures/pivot_calc_items.tsv``."""
    method = (
        "each case's workbook (capture/pivot_calc_items.py) opened, in some the changed source "
        "copied over the pivot's source, and the pivot table refreshed through AppleScript (copy "
        "range, refresh table), and an .xlsx copy saved"
    )
    return pivot_totals.mac_refreshes(SUITE, "capture/pivot_calc_items.py", list(CASES), before,
                                      ref, method, pivot_slicers.records, '"PT"')  # fmt: skip


if __name__ == "__main__":
    cli.main(__doc__, {
        "cases": (cases, ["xlrecalc:path"], "write the cases' workbooks from xlrecalc"),
        "write": (windows_write, ["job_id", "out:path"], "write the Windows job's folder"),
        "read": (windows_read, ["job:path", "result:path"], "read the Windows job's result"),
        "mac": (mac, [], "run the capture in Excel for Mac"),
    })  # fmt: skip
