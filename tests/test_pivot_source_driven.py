"""Tables something drives, refreshed after their source renamed a header or gained a column
(capture ``pivot_source_driven``, both platforms)."""

from __future__ import annotations

import dataclasses
import io
import re
import zipfile

import pytest
from capture import pivot_source_driven

import xlio
from tests.test_pivot_refresh import CAPTURES, _rows
from tests.test_pivot_slicers import _captured, _plain, _refreshed


def _moved(data: bytes, rows: list[list[str]]) -> bytes:
    """The base with its cache's range as Excel moves it when the column goes in."""
    excel = next(r[2] for r in rows if r[0] == "part" and "CacheDefinition" in r[1])
    ref = re.search(r'<worksheetSource ref="([^"]*)"', excel)
    assert ref is not None
    out = io.BytesIO()
    with zipfile.ZipFile(io.BytesIO(data)) as src, zipfile.ZipFile(out, "w") as dst:
        for info in src.infolist():
            part = src.read(info)
            if info.filename.startswith("xl/pivotCache/pivotCacheDefinition"):
                part = re.sub(rb'(<worksheetSource ref=")[^"]*"',
                              rb"\g<1>" + ref[1].encode() + b'"', part)  # fmt: skip
            dst.writestr(info, part)
    return out.getvalue()


@pytest.mark.parametrize("platform", ["windows", "mac"])
@pytest.mark.parametrize("case", list(pivot_source_driven.CASES))
def test_a_source_changed_beside_what_drives_the_table(case, platform):
    """A field renamed leaves with its slicer, filters, sort, grouping and calculated items, and
    the values shown relative to it are shown normally; the data field, with the sorts and filters
    by its values; any other field, and one inserted, only renumbers them."""
    folder = CAPTURES / "windows" if platform == "windows" else CAPTURES
    rows = _rows(folder / "pivot_source_driven.tsv", case)
    data = _moved(pivot_source_driven._base(case), rows)
    refreshes = _captured(rows, data)
    base, change = pivot_source_driven.CASES[case]
    if base == "label" and change != "own":
        refreshes = {
            k: dataclasses.replace(r, kept_records={
                "Region": ["t" in v for v in r.source["Region"]]})
            for k, r in refreshes.items()
        }  # fmt: skip
    after = _refreshed(data, refreshes, platform)
    ours, excel = _plain(pivot_source_driven.records(after), case), _plain(rows, case)
    # ">" in an attribute, which Excel for Mac leaves as it is
    assert [r.replace("&gt;", ">") for r in ours] == [r.replace("&gt;", ">") for r in excel]
    views = r"(slicers|slicerCaches|timelines|timelineCaches)/[^/]+\.xml$"
    with zipfile.ZipFile(io.BytesIO(after)) as z:
        ours = sorted(re.sub(r"\d+", "", n) for n in z.namelist() if re.search(views, n))
    assert ours == sorted(re.sub(r"\d+", "", r[1]) for r in rows if re.search(views, r[1]))


def test_a_slicer_gone_with_its_field_leaves_no_name_and_no_shape():
    rows = _rows(CAPTURES / "windows" / "pivot_source_driven.tsv", "slicer_own")
    data = pivot_source_driven._base("slicer_own")
    with xlio.open(io.BytesIO(_refreshed(data, _captured(rows, data), "windows"))) as book:
        assert not book.slicer_caches
        assert not [n for n in book.defined_names if n.name.startswith("Slicer_")]
        assert not book["Pivot"].slicers
        assert not [p for p in book.parts if "drawing" in p]
