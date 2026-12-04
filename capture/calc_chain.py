"""How Excel's save changes the calculation chain when formula cells change.

    uv run python -m capture.calc_chain bases JOB_ID OUT_DIR      # the base's job, for Windows
    uv run python -m capture.calc_chain keep JOB_DIR RESULT_DIR   # files/excel/chain_base.xlsx
    uv run python -m capture.calc_chain write JOB_ID OUT_DIR      # the cases' job, for Windows
    uv run python -m capture.calc_chain read JOB_DIR RESULT_DIR   # .../windows/calc_chain.tsv

A base with formulas on two sheets (:func:`build`) is built with XlsxWriter and saved once by
Excel for Windows (the ``bases`` job), which writes its calculation chain; ``keep`` stores that
save as ``tests/files/excel/chain_base.xlsx``. The cases (:data:`CASES`) open a copy of it, write
over, clear or rewrite formula cells through the job format's ``write`` (``null`` clears a cell)
and save an ``.xlsx`` copy. Recorded per case: each entry of ``xl/calcChain.xml`` as written, in
order, or ``absent``; and whether the workbook's relationships and the content types name it.
"""

from __future__ import annotations

import io
import re
import zipfile
from pathlib import Path

from capture import apply_job, cli
from capture.fixtures import OUTPUT, strip

SUITE = "calc_chain"
BASE = OUTPUT / "chain_base.xlsx"


def build(path: Path) -> None:
    """The base: formulas on two sheets.

    Sheet1: numbers in A1:A3, ``=A<n>*2`` in B1:B3, ``=SUM(B1:B3)`` in C1; Sheet2: two formulas
    on Sheet1's total in A1:A2 and a number in A3.
    """
    import xlsxwriter

    wb = xlsxwriter.Workbook(str(path))
    one, two = wb.add_worksheet("Sheet1"), wb.add_worksheet("Sheet2")
    for r in range(3):
        one.write_number(r, 0, r + 1)
        one.write_formula(r, 1, f"=A{r + 1}*2")
    one.write_formula(0, 2, "=SUM(B1:B3)")
    two.write_formula(0, 0, "=Sheet1!C1+1")
    two.write_formula(1, 0, "=A1*2")
    two.write_number(2, 0, 7)
    wb.close()


def _values(cells: str, values: list[list[object]]) -> dict[str, object]:
    return {"op": "write", "range": cells, "values": values}


CASES: dict[str, list[dict[str, object]]] = {
    "base": [],
    "overwrite": [_values("Sheet1!B2", [[5]])],
    "clear": [_values("Sheet1!B3", [[None]])],
    "formula again": [{"op": "write", "range": "Sheet1!B1", "formulas": [["=A1*3"]]}],
    "first of a sheet": [_values("Sheet2!A1", [[1]])],
    "a sheet's last": [_values("Sheet2!A1:A2", [[None], [None]])],
    "all": [_values("Sheet1!B1:C3", [[None, None]] * 3), _values("Sheet2!A1:A2", [[None], [None]])],
}
"""The cases: a formula overwritten by a number, cleared, rewritten as another formula; the first
entry of Sheet2's run; every formula of Sheet2; every formula."""


def records(data: bytes) -> list[list[str]]:
    """(kind, index, xml): each chain entry in order, and where the package names the part."""
    with zipfile.ZipFile(io.BytesIO(data)) as z:
        names = set(z.namelist())
        chain = z.read("xl/calcChain.xml").decode() if "xl/calcChain.xml" in names else None
        rels = z.read("xl/_rels/workbook.xml.rels").decode()
        types = z.read("[Content_Types].xml").decode()
    out = [["rel", "", str("calcChain" in rels)], ["type", "", str("calcChain" in types)]]
    if chain is None:
        return [*out, ["chain", "", "absent"]]
    entries = re.findall(r"<(?:\w+:)?c\b[^>]*/>", chain)
    return [*out, *(["entry", str(k), e] for k, e in enumerate(entries))]


def bases_write(job_id: str, out: Path) -> Path:
    """The base's job: the base built, opened and saved as ``.xlsx``."""
    built = out / f"{job_id}-built.xlsx"
    built.parent.mkdir(parents=True, exist_ok=True)
    build(built)
    purpose = "calc_chain: open a workbook with formulas on two sheets and save an .xlsx copy"
    return apply_job.write(job_id, out, purpose, {"base": []}, built)


def keep(job: Path, result: Path) -> Path:
    """The base's save, stripped, as ``tests/files/excel/chain_base.xlsx``."""
    del job
    BASE.write_bytes(strip((result / "artifacts" / "case00.saved.xlsx").read_bytes()))
    return BASE


def windows_write(job_id: str, out: Path) -> Path:
    """The cases' job."""
    purpose = ("calc_chain: open a workbook Excel saved, write over, clear or rewrite formula "
               "cells and save an .xlsx copy")  # fmt: skip
    return apply_job.write(job_id, out, purpose, CASES, BASE)


def windows_read(job: Path, result: Path) -> Path:
    """``tests/captures/windows/calc_chain.tsv`` and its job."""
    method = ["method: the job beside this file opens a copy of tests/files/excel/chain_base.xlsx",
              "  per case through the object model, writes values or formulas (write) and saves",
              "  an .xlsx copy; recorded: each entry of xl/calcChain.xml in order (or absent),",
              "  and whether the workbook's relationships and the content types name it",
              ]  # fmt: skip
    return apply_job.read(SUITE, "capture/calc_chain.py", method, job, result, CASES, records)


if __name__ == "__main__":
    cli.main(__doc__, {
        "bases": (bases_write, ["job_id", "out:path"], "write the base's job folder"),
        "keep": (keep, ["job:path", "result:path"], "keep the base Excel saved"),
        "write": (windows_write, ["job_id", "out:path"], "write the cases' job folder"),
        "read": (windows_read, ["job:path", "result:path"], "read the cases' job result"),
    })  # fmt: skip
