"""Data Validation's Clear All through ``xlio.edit.Sheet.clear_data_validations``, against Excel.

Each case of capture ``dv_clear`` (both platforms) is rebuilt (its base, the range cleared) and
the sheet's ``dataValidations`` and ``extLst`` compared, whole, with Excel's saved sheet (the
revision ids Excel's save gives every rule aside).
"""

from __future__ import annotations

import re
from pathlib import Path

import pytest

pytest.importorskip("xlsxwriter")
from capture import dv_clear

import xlio.edit
from xlio import DataValidation
from xlio._clear import parse_box

CAPTURES = Path(__file__).parent / "captures"
_UID = re.compile(r' xr:uid="\{[0-9A-F-]+\}"')  # Excel's save gives every rule one
PLATFORMS = {"mac": CAPTURES / "dv_clear.tsv", "windows": CAPTURES / "windows" / "dv_clear.tsv"}


def _captured(path: Path, case: str) -> list[list[str]]:
    out = []
    for line in path.read_text(encoding="utf-8").splitlines():
        if line.startswith(("#", "case\t")):
            continue
        name, kind, index, xml = line.split("\t")
        if name == case:
            out.append([kind, index, _UID.sub("", xml)])
    return out


@pytest.mark.parametrize("platform", list(PLATFORMS))
@pytest.mark.parametrize("case", list(dv_clear.CASES))
def test_clear_all_is_excel_s(tmp_path, case, platform):
    path = PLATFORMS[platform]
    if not path.exists():
        pytest.skip(f"no capture for {platform}")
    base, out = tmp_path / "base.xlsx", tmp_path / "out.xlsx"
    dv_clear.base(base)
    box = parse_box(dv_clear.CASES[case][0])
    assert box is not None
    with xlio.edit.open(base) as package:
        package.sheet("Data").clear_data_validations(*box)
        package.save(out)
    assert dv_clear.records(out.read_bytes()) == _captured(path, case)


def test_a_rule_added_earlier_is_cut_and_one_added_later_kept(tmp_path):
    base, out = tmp_path / "base.xlsx", tmp_path / "out.xlsx"
    dv_clear.base(base)
    rule = DataValidation("whole", formula1="1")
    with xlio.edit.open(base) as package:
        sheet = package.sheet("Data")
        sheet.add_data_validation([(1, 6, 4, 6)], rule)  # F1:F4
        sheet.clear_data_validations(2, 1, 2, 6)  # A2:F2
        sheet.add_data_validation([(2, 1, 2, 6)], rule)
        package.save(out)
    with xlio.open(out) as wb:
        assert [v.sqref for v in wb["Data"].data_validations] == [
            "A1 A3:A10", "D8 B1:C1 B3:C5", "F1 F3:F4", "A2:F2", "E1 E3:E5"
        ]  # fmt: skip
