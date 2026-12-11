"""What Excel writes refreshing pivot tables whose row fields are in different forms, and tables in
the classic layout with values alone.

    uv run python -m capture.pivot_mixed_forms write JOB_ID OUT_DIR     # the Windows job
    uv run python -m capture.pivot_mixed_forms read JOB_DIR RESULT_DIR  # windows/<suite>.tsv
    uv run python -m capture.pivot_mixed_forms mac                      # <suite>.tsv

Each case's base is a table of capture ``pivot_options`` (``tests/files/pivot_options/``: ``r1``,
Region and Product on the rows, Year on the columns, Sum of Amount; ``rc``, the same with Count of
Amount beside it; ``fx``, with six data fields) or ``pivot_three_fields``
(``tests/files/pivot_three_fields/``: ``t``, Region, Product and Channel on the rows, Size on the
columns). Mixed forms: each row field, in order, in compact (``c``), outline (``o``) or tabular
form (``t``), as Field Settings > Layout & Print writes it (the pivot field's ``compact`` and
``outline``), with the outer fields' subtotals at the bottom (``bottom``) or none (``none``), the
first item of the outermost field collapsed (``fold``), labels merged (``merge``) or repeated
(``repeat``), no column field (``alone``), or the table's own compact flags off (``flat``). Classic
layout (``gridDropZones``, "Classic PivotTable layout"): the data fields alone, on the columns or on
the rows (``rows``), tabular (``tab``) or not, with Region on the page fields (``page``), the
Values row shown (``shown``) or not. Each case is opened, its pivot table refreshed (on Windows by
the job's ``refresh_pivot``, an operation listed at
https://github.com/sheetmill/sheetmill/blob/6fd4ff02cfcef659d9aad7e5c33f8a6fc57f355a/docs/capture-jobs.md,
on the Mac through AppleScript, refresh table) and an ``.xlsx`` copy saved. Recorded per case as
``capture/pivot_layout_options.py`` records it: the pivot parts, sheet ``Pivot``'s cells with their
formats, and its merged ranges.
"""

from __future__ import annotations

import io
import re
import zipfile
from pathlib import Path

from capture import apply_job, cli, pivot_options, pivot_three_fields, pivot_totals
from capture.pivot_layout_options import _FILL, records

SUITE = "pivot_mixed_forms"
_BASES = {
    "r1": pivot_options.FILES / "r1.xlsx",
    "rc": pivot_options.FILES / "rc.xlsx",
    "fx": pivot_options.FILES / "fx.xlsx",
    "t": pivot_three_fields.FILES / "rows_compact.before.xlsx",
}
_FORMS = {"c": "", "o": ' compact="0"', "t": ' compact="0" outline="0"'}
# case: (base, the row fields' forms, options)
MIXED: dict[str, tuple[str, str, tuple[str, ...]]] = {
    **{f"{b}_{f}": (b, f, ()) for b in ("r1", "rc") for f in ("ct", "tc", "to", "ot")},
    **{f"{b}_{f}": (b, f, ()) for b, forms in (
        ("t", ("cct", "ctc", "ctt", "tcc", "tct", "ttc", "cto", "oct", "toc", "coc")),
    ) for f in forms},
    **{f"r1_{f}_{o}": ("r1", f, (o,)) for f in ("ct", "tc")
       for o in ("bottom", "none", "fold", "merge", "repeat", "flat", "alone")},
    "rc_tc_alone": ("rc", "tc", ("alone",)),
    "rc_ct_alone": ("rc", "ct", ("alone",)),
}  # fmt: skip
CLASSIC: dict[str, tuple[str, str, tuple[str, ...]]] = {
    f"classic_{'_'.join((b, *o))}": (b, "", o)
    for b, o in (
        ("rc", ()), ("rc", ("tab",)), ("rc", ("shown",)), ("rc", ("tab", "shown")),
        ("fx", ("tab",)), ("rc", ("rows",)), ("rc", ("rows", "tab")), ("fx", ("rows", "tab")),
        ("rc", ("page", "tab")), ("rc", ("rows", "page", "tab")),
    )
}  # fmt: skip
CASES = {**MIXED, **CLASSIC}
_FIELD = re.compile(r"<pivotField\b[^>]*?/>|<pivotField\b[^>]*>.*?</pivotField>", re.S)


def _without_values_row_hidden(xml: str) -> str:
    return re.sub(r'\shideValuesRow="1"', "", xml)


def _mixed(xml: str, forms: str, options: tuple[str, ...]) -> str:
    """The row fields in ``forms``, with the options."""
    fields = list(_FIELD.finditer(xml))
    rows = [k for k, m in enumerate(fields) if 'axis="axisRow"' in m[0]]
    assert len(rows) == len(forms)
    out, at = "", 0
    for k, m in enumerate(fields):
        body = m[0]
        if k in rows:
            place = rows.index(k)
            attributes = _FORMS[forms[place]]
            outer = place < len(rows) - 1
            if outer and "bottom" in options:
                attributes += ' subtotalTop="0"'
            if outer and "none" in options:
                attributes += ' defaultSubtotal="0"'
                body = body.replace('<item t="default"/>', "")
                count = len(re.findall("<item ", body))
                body = re.sub(r'<items count="\d+"', f'<items count="{count}"', body)
            if place == 0 and "fold" in options:
                body = re.sub(r'<item x="(\d+)"/>', r'<item x="\1" sd="0"/>', body, count=1)
            if outer and "repeat" in options:
                body = body.replace("</pivotField>", f"{_FILL}</pivotField>")
            body = body.replace('axis="axisRow"', f'axis="axisRow"{attributes}', 1)
        elif 'axis="axisCol"' in body and "alone" in options:
            body = '<pivotField showAll="0"/>'
        out += xml[at : m.start()] + body
        at = m.end()
    xml = out + xml[at:]
    if "alone" in options:
        values = '<field x="-2"/>' in xml
        fields_xml = '<colFields count="1"><field x="-2"/></colFields>' if values else ""
        xml = re.sub(r"<colFields\b.*?</colFields>", fields_xml, xml, flags=re.S)
        xml = re.sub(r"<colItems\b.*?</colItems>", '<colItems count="1"><i/></colItems>', xml,
                     flags=re.S)  # fmt: skip
    if "merge" in options:
        xml = xml.replace(' name="PT"', ' mergeItem="1" name="PT"', 1)
    if "flat" in options:
        xml = xml.replace(' name="PT"', ' compact="0" compactData="0" name="PT"', 1)
    return xml


def _classic(xml: str, options: tuple[str, ...]) -> str:
    """The data fields alone, in the classic layout."""
    form = ' compact="0" outline="0"' if "tab" in options else ""

    def off(m: re.Match[str]) -> str:
        head = m[0][: m[0].index(">")]
        if "axis=" not in head:
            return m[0].replace("<pivotField", f"<pivotField{form}", 1)
        if "page" in options and m[0] == first:
            return m[0].replace('axis="axisRow"', f'axis="axisPage"{form}', 1)
        data = ' dataField="1"' if "dataField=" in head else ""
        return f'<pivotField{data}{form} showAll="0"/>'

    first = next(m[0] for m in _FIELD.finditer(xml) if 'axis="axisRow"' in m[0])
    number = [m[0] for m in _FIELD.finditer(xml)].index(first)
    xml = _FIELD.sub(off, xml)
    xml = re.sub(r"<(row|col)(Fields|Items)\b.*?</\1\2>", "", xml, flags=re.S)
    one = '{0}Fields count="1"><field x="-2"/></{0}Fields><{0}Items count="1"><i/></{0}Items>'
    blank = '<{0}Items count="1"><i/></{0}Items>'
    mine, other = ("row", "col") if "rows" in options else ("col", "row")
    lines = {mine: "<" + one.format(mine), other: blank.format(other)}
    lines = {"row": lines["row"], "col": lines["col"]}
    pages = (f'<pageFields count="1"><pageField fld="{number}" hier="-1"/></pageFields>'
             if "page" in options else "")  # fmt: skip
    xml = xml.replace("</pivotFields>", f"</pivotFields>{lines['row']}{lines['col']}{pages}", 1)
    attributes = ' gridDropZones="1"' + (' dataOnRows="1"' if "rows" in options else "")
    if "tab" in options:
        attributes += ' compact="0" compactData="0"'
    xml = xml.replace(' name="PT"', f'{attributes} name="PT"', 1)
    if "page" in options:
        xml = re.sub(r"<location [^>]*?/>", lambda m: re.sub(
            r'\s(rowPageCount|colPageCount)="\d+"', "", m[0]).replace(
                "/>", ' rowPageCount="1" colPageCount="1"/>'), xml)  # fmt: skip
    return _without_values_row_hidden(xml) if "shown" in options else xml


def _base(case: str) -> bytes:
    base, forms, options = CASES[case]
    out = io.BytesIO()
    with zipfile.ZipFile(_BASES[base]) as src, zipfile.ZipFile(out, "w") as dst:
        for info in src.infolist():
            body = src.read(info)
            if re.fullmatch(r"xl/pivotTables/pivotTable\d+\.xml", info.filename):
                xml = body.decode("utf-8")
                xml = _mixed(xml, forms, options) if case in MIXED else _classic(xml, options)
                body = xml.encode("utf-8")
            dst.writestr(info, body)
    return out.getvalue()


def bases(folder: Path) -> dict[str, Path]:
    folder.mkdir(parents=True, exist_ok=True)
    out = {}
    for case in CASES:
        out[case] = folder / f"{SUITE}_{case}.xlsx"
        out[case].write_bytes(_base(case))
    return out


def _steps() -> dict[str, list[dict[str, object]]]:
    return {case: [{"op": "refresh_pivot", "pivot": "PT"}] for case in CASES}


def windows_write(job_id: str, out: Path) -> Path:
    """The Windows job's folder."""
    purpose = (
        f"{SUITE}: open a workbook whose pivot table mixes row forms or has values alone in the "
        "classic layout, refresh the pivot table and save an .xlsx copy"
    )
    return apply_job.write(job_id, out, purpose, _steps(), bases(out / f"{job_id}.bases"))


def windows_read(job: Path, result: Path) -> Path:
    """``tests/captures/windows/pivot_mixed_forms.tsv`` and its job."""
    method = [
        "method: the job beside this file opens a copy of each case's base (written by",
        "  capture/pivot_mixed_forms.py from a table Excel built), refreshes the pivot",
        "  table (refresh_pivot) and saves an .xlsx copy",
    ]
    return apply_job.read(SUITE, "capture/pivot_mixed_forms.py", method, job, result,
                          _steps(), records)  # fmt: skip


def mac() -> Path:
    """The Mac capture: ``tests/captures/pivot_mixed_forms.tsv``."""
    method = (
        "each case's base (written by capture/pivot_mixed_forms.py from a table Excel for "
        "Windows built) opened, the pivot table refreshed through AppleScript (refresh table), "
        "and an .xlsx copy saved"
    )
    return pivot_totals.mac_refreshes(SUITE, "capture/pivot_mixed_forms.py", list(CASES),
                                      _base, lambda _: None, method, records)  # fmt: skip


if __name__ == "__main__":
    cli.main(__doc__, {
        "write": (windows_write, ["job_id", "out:path"], "write the Windows job's folder"),
        "read": (windows_read, ["job:path", "result:path"], "read the Windows job's result"),
        "mac": (mac, [], "run the capture in Excel for Mac"),
    })  # fmt: skip
