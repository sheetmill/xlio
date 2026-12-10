"""``xlio.edit.Sheet.set_page_setup`` against the object model's page setup (``page_setup``).

What Excel takes from the machine's printer is set aside: on Windows ``paperSize`` (where the
case sets none) and the printer settings part's ``r:id``, on the Mac ``horizontalDpi`` and
``verticalDpi``.
"""

from __future__ import annotations

import io
import re
from pathlib import Path

import pytest

pytest.importorskip("xlsxwriter")  # the capture modules build their bases with it

from capture import page_setup

import xlio.edit
from xlio import HeaderFooter, PageMargins, PrintOptions
from xlio.edit import PageSetupChange

CAPTURES = Path(__file__).parent / "captures"
CHANGES = {
    "landscape": PageSetupChange(orientation="landscape"),
    "a4": PageSetupChange(paper_size=9),
    "zoom": PageSetupChange(scale=75),
    "fit wide": PageSetupChange(fit_to_page=True, fit_to_width=1, fit_to_height=0),
    "margins": PageSetupChange(margins=PageMargins(0.5, 0.5, 1, 1, 0.25, 0.25)),
    "headers": PageSetupChange(header_footer=HeaderFooter(odd_header="&C&P",
                                                          odd_footer="&L&D&RPage &P of &N")),
    "options": PageSetupChange(options=PrintOptions(grid_lines=True, headings=True,
                                                    horizontal_centered=True,
                                                    vertical_centered=True)),
    "first page": PageSetupChange(first_page_number=3),
    "order": PageSetupChange(page_order="overThenDown"),
    "mono draft": PageSetupChange(black_and_white=True, draft=True),
}  # fmt: skip


def _captured(platform: str) -> dict[str, list[list[str]]]:
    folder = CAPTURES / "windows" if platform == "windows" else CAPTURES
    out: dict[str, list[list[str]]] = {}
    for line in (folder / "page_setup.tsv").read_text(encoding="utf-8").splitlines():
        if line and not line.startswith(("#", "case\t")):
            case, *rest = line.split("\t")
            out.setdefault(case, []).append(rest)
    return out


def _plain(rows: list[list[str]], case: str) -> list[tuple[str, str]]:
    out = []
    for kind, name, xml in rows:
        if kind != "sheet":
            continue
        xml = re.sub(r'\s+(?:r:id|horizontalDpi|verticalDpi)="[^"]*"', "", xml)
        if case != "a4":
            xml = re.sub(r'\s+paperSize="9"', "", xml)
        out.append((name, re.sub(r" xmlns(?::\w+)?=\"[^\"]*\"", "", xml)))
    return out


@pytest.mark.parametrize("platform", ["mac", "windows"])
@pytest.mark.parametrize("case", list(page_setup.CASES))
def test_page_setup_as_excel_writes_it(tmp_path, platform, case):
    captured = _captured(platform)[case]
    if captured[0][0] == "refused":
        pytest.skip(f"Excel for Mac's AppleScript does not set {case}")
    base = page_setup.bases(tmp_path)[case]
    out = io.BytesIO()
    with xlio.edit.open(base) as package:
        package.sheet("Data").set_page_setup(CHANGES[case])
        package.save_to(out)
    assert _plain(page_setup.records(out.getvalue()), case) == _plain(captured, case)


def test_later_fields_join_earlier_ones(tmp_path):
    base = page_setup.bases(tmp_path)["zoom"]
    out = io.BytesIO()
    with xlio.edit.open(base) as package:
        sheet = package.sheet("Data")
        sheet.set_page_setup(PageSetupChange(scale=75))
        sheet.set_page_setup(PageSetupChange(orientation="landscape"))
        package.save_to(out)
    with xlio.open(io.BytesIO(out.getvalue())) as book:
        setup = book["Data"].page_setup
        assert (setup.scale, setup.orientation) == (75, "landscape")


@pytest.mark.parametrize("bad", [{"scale": 5}, {"fit_to_width": -1}])
def test_page_setup_refuses_what_excel_refuses(bad):
    with pytest.raises(ValueError, match=r"scale|fit_to"):
        PageSetupChange(**bad)
