"""Data validation added by the private writer (``xlio._validation``), as Excel saves it.

Capture ``add_parts`` (both platforms) holds the validations Excel saved: four in
``<dataValidations>`` and one referring to another sheet in the extension. The writer's
elements for the same rules equal Excel's but for the revision ids, which are random.
"""

from __future__ import annotations

import re
import zipfile
from contextlib import ExitStack
from pathlib import Path

import pytest

pytest.importorskip("xlsxwriter")
from capture import note_anchor

import xlio
from xlio._book import Book
from xlio._datavalidation import DataValidation
from xlio._edit import PackageEdit
from xlio._validation import base_element, prepare, x14_element
from xlio._write import Layout, apply

CAPTURES = Path(__file__).parent / "captures"
RULES = [
    ((1, 1, 5, 1), DataValidation("list", formula1='"Open,Closed"')),
    ((1, 2, 5, 2), DataValidation("whole", formula1="0", formula2="10", error_style="warning",
                                  prompt_title="Count", prompt="0 to 10")),
    ((1, 3, 5, 3), DataValidation("custom", formula1="C1>A1")),
    ((1, 5, 5, 5), DataValidation("textLength", "lessThanOrEqual", "5",
                                  show_error_message=False)),
]  # fmt: skip
ELSEWHERE = ((1, 4, 5, 4), DataValidation("list", formula1="Lists!$A$1:$A$2", extension=True))


def _uids(text: str) -> str:
    return re.sub(r'xr:uid="\{[0-9A-F-]{36}\}"', 'xr:uid="{}"', text)


def _record(path: Path, index: str) -> str:
    rows = [line.split("\t") for line in path.read_text(encoding="utf-8").splitlines()]
    return next(r[3] for r in rows if r[:3] == ["validation saved", "sheet", index])


@pytest.mark.parametrize(
    "path", [CAPTURES / "add_parts.tsv", CAPTURES / "windows" / "add_parts.tsv"]
)
def test_the_elements_are_excel_s(path):
    ours = "".join(base_element("", v, [box], True) for box, v in RULES)
    assert _uids(f'<dataValidations count="4">{ours}</dataValidations>') == _uids(
        _record(path, "dataValidations")
    )
    assert _uids(x14_element(ELSEWHERE[1], [ELSEWHERE[0]], True)) in _uids(
        _record(path, "extLst 0")
    )


def test_validation_is_added_where_the_sheet_has_none(tmp_path):
    base, out = tmp_path / "plain.xlsx", tmp_path / "out.xlsx"
    note_anchor._plain(base)
    hooks, inserts = prepare([([box], v) for box, v in [*RULES, ELSEWHERE]], declares_xr=False)
    with Book(base, None) as book, ExitStack() as stack:
        edit = PackageEdit(book.package)
        layout = Layout(rows={}, elements=hooks, inserts=inserts)
        apply(book, edit, stack, {}, edits={"Data": {}}, layouts={"Data": layout},
              full_calc_on_load=None)  # fmt: skip
        edit.save(out, base)
    with zipfile.ZipFile(out) as z:
        sheet = z.read("xl/worksheets/sheet1.xml").decode()
    assert re.search(r"</sheetData><dataValidations count=\"4\">.*</dataValidations><pageMargins",
                     sheet)  # fmt: skip
    assert re.search(r"<extLst><ext uri=\"\{CCE6A557-97BC-4b89-ADB6-D9C93CAAB3DF\}\".*"
                     r"<xm:sqref>D1:D5</xm:sqref>.*</extLst></worksheet>", sheet)  # fmt: skip
    with xlio.open(out) as wb:
        assert list(wb["Data"].cells("A1"))


@pytest.mark.parametrize(
    ("case", "box", "rule"),
    [("dv list", (2, 1, 6, 1), DataValidation("list", formula1='"Open,Closed"')),
     ("dv whole", (2, 2, 6, 2), DataValidation("whole", formula1="0", formula2="10",
                                               error_style="warning", prompt_title="Count",
                                               prompt="0 to 10")),
     ("dv elsewhere", (2, 3, 6, 3), DataValidation("list", formula1="Lists!$A$1:$A$2",
                                                   extension=True))],
)  # fmt: skip
def test_validation_excel_adds(case, box, rule):
    """Capture ``add_ops`` (Windows): validation Excel adds is saved in the same form."""
    path = CAPTURES / "windows" / "add_ops.tsv"
    rows = [line.split("\t") for line in path.read_text(encoding="utf-8").splitlines()]
    found = {r[2]: r[3] for r in rows if r[:2] == [case, "sheet"]}
    if rule.extension:
        assert _uids(x14_element(rule, [box], True)) in _uids(found["extLst 0"])
    else:
        ours = f'<dataValidations count="1">{base_element("", rule, [box], True)}</dataValidations>'
        assert _uids(ours) == _uids(found["dataValidations"])
