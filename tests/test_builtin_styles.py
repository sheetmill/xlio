"""Named cell styles applied through ``xlio.edit.Styles.style_format``, against Excel's.

Each case of captures ``cell_styles`` and ``cell_style_defs`` (the ``office`` and ``arial``
bases; the ``aptos`` base's theme Excel did not keep) is rebuilt and its steps made through
``xlio.edit``, on the capture's platform: a link's cell given the Hyperlink style, a border by
``cell_format``, a style by ``style_format``. Compared with Excel's saved workbook: every cell's
format resolved to its records (font, fill, border, number format, apply flags) and its style's
(the ``cellStyle`` and its style format resolved the same way), the names of ``cellStyles`` in
order, and the number format records. Excel orders added records at its save, so indexes are not
compared, nor number format records that no cell's or style's format uses (Excel's save drops
them; xlio keeps them).
"""

from __future__ import annotations

import importlib.util
import re
from pathlib import Path
from typing import Any

import pytest

pytest.importorskip("xlsxwriter")
from capture import cell_style_defs, cell_style_more, cell_styles
from capture.style_apply import BASE

import xlio.edit
from xlio._builtin_styles import STYLES
from xlio.edit import Change

ROOT = Path(__file__).resolve().parent.parent
CAPTURES = Path(__file__).parent / "captures"
_ATTR = re.compile(r'(\w+)="([^"]*)"')
Rows = list[tuple[str, str, str]]


def _rows(path: Path, case: str) -> Rows:
    out = []
    for line in path.read_text(encoding="utf-8").splitlines():
        if line.startswith(("#", "case\t")):
            continue
        name, kind, index, xml = line.split("\t")
        if name == case:
            out.append((kind, index, xml))
    return out


def _resolved(rows: Rows) -> dict[str, Any]:
    lists: dict[str, dict[int, str]] = {}
    cells = {}
    for kind, index, xml in rows:
        if " " in index:
            name, k = index.split(" ")
            lists.setdefault(name, {})[int(k)] = xml
        elif kind == "cell" and xml.isdigit():
            cells[index] = int(xml)
    styles = {}
    for record in lists.get("cellStyles", {}).values():
        attrs = dict(_ATTR.findall(record))
        styles[int(attrs["xfId"])] = (attrs["name"], attrs.get("builtinId"))

    def parts(xf: str) -> tuple[str, ...]:
        a = dict(_ATTR.findall(xf))
        flags = tuple(sorted(f"{k}={v}" for k, v in a.items() if k.startswith("apply")))
        return (
            lists["fonts"][int(a.get("fontId", "0"))],
            lists["fills"][int(a.get("fillId", "0"))],
            lists["borders"][int(a.get("borderId", "0"))],
            a.get("numFmtId", "0"),
            re.sub(r"<xf\b[^>]*?/?>|</xf>", "", xf),
            *flags,
        )

    out: dict[str, Any] = {}
    for ref, s in cells.items():
        xf = lists["cellXfs"][s]
        style = int(dict(_ATTR.findall(xf)).get("xfId", "0"))
        out[ref] = (parts(xf), styles.get(style), parts(lists["cellStyleXfs"][style]))
    out["cellStyles"] = [
        dict(_ATTR.findall(r))["name"] for _, r in sorted(lists.get("cellStyles", {}).items())
    ]
    used = {dict(_ATTR.findall(lists["cellXfs"][s])).get("numFmtId", "0") for s in cells.values()}
    used |= {dict(_ATTR.findall(xf)).get("numFmtId", "0") for xf in lists["cellStyleXfs"].values()}
    # Excel's save drops a record no format in use names; xlio keeps it
    out["numFmts"] = sorted(
        r for r in lists.get("numFmts", {}).values() if dict(_ATTR.findall(r))["numFmtId"] in used
    )
    return out


def _apply(base: Path, out: Path, steps: list[tuple[str, ...]], platform: str) -> None:
    with xlio.open(base) as wb:
        own = {(c.row, c.column): c.style for c in wb["Data"].cells() if c.style}
    with xlio.edit.open(base, platform=platform) as package:  # type: ignore[arg-type]
        sheet, styles = package.sheet("Data"), package.styles
        for step in steps:
            ref = xlio.CellRef(int(step[1][1:]), ord(step[1][0]) - 64)
            at = (ref.row, ref.column)
            s = own.get(at, 0)
            if step[0] == "link":
                s = styles.style_format(s, "Hyperlink")
            elif step[0] == "border":
                s = styles.cell_format(s, Change(borders={"bottom": "thin"}))
            else:
                s = styles.style_format(s, step[2])
            own[at] = s
            sheet.set_style(*at, s)
        package.save(out)


def _check(tmp_path: Path, path: Path, case: str, base: Path, steps: list[tuple[str, ...]],
           platform: str) -> None:  # fmt: skip
    excel = _rows(path, case)
    if any(kind == "refused" for kind, _, _ in excel):
        pytest.skip(f"not captured on {platform}: {case}")
    out = tmp_path / "out.xlsx"
    _apply(base, out, steps, platform)
    ours = cell_styles.records(out.read_bytes())
    assert _resolved([tuple(r) for r in ours]) == _resolved(excel)  # type: ignore[misc]


PLATFORMS = {"windows": CAPTURES / "windows", "mac": CAPTURES}


@pytest.mark.parametrize("platform", list(PLATFORMS))
@pytest.mark.parametrize("case", list(cell_styles.CASES))
def test_cell_styles_case_is_excel_s(tmp_path, case, platform):
    path = PLATFORMS[platform] / "cell_styles.tsv"
    _check(tmp_path, path, case, BASE, cell_styles.CASES[case], platform)


DEFS = [c for c, (b, _) in cell_style_defs.CASES.items() if b != "aptos"]


@pytest.mark.parametrize("platform", list(PLATFORMS))
@pytest.mark.parametrize("case", DEFS)
def test_builtin_style_is_excel_s(tmp_path, case, platform):
    base_name, step = cell_style_defs.CASES[case]
    base = tmp_path / "base.xlsx"
    cell_style_defs.BASES[base_name](base)
    path = PLATFORMS[platform] / "cell_style_defs.tsv"
    _check(tmp_path, path, case, base, [step], platform)


def test_the_table_is_what_the_tool_derives():
    spec = importlib.util.spec_from_file_location(
        "builtin_styles", ROOT / "tools/builtin_styles.py"
    )
    assert spec is not None
    assert spec.loader is not None
    tool = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(tool)
    assert tool.data() == STYLES


def test_unknown_styles_are_refused_and_names_compared_case_aside():
    with xlio.edit.open(BASE, platform="mac") as package:
        with pytest.raises(KeyError):
            package.styles.style_format(0, "No Such Style")
        assert package.styles.style_format(0, "good") == package.styles.style_format(0, "Good")
        assert package.styles.style_format(0, "20% - Accent1") > 0


MORE = {"windows": cell_style_more.WINDOWS_CASES, "mac": cell_style_more.MAC_CASES}


@pytest.mark.parametrize(("platform", "case"), [(p, c) for p, cases in MORE.items() for c in cases])
def test_more_cases_are_excel_s(tmp_path, platform, case):
    path = PLATFORMS[platform] / "cell_style_more.tsv"
    if not path.exists():
        pytest.skip(f"no capture for {platform}")
    base_name, step = MORE[platform][case]
    base = tmp_path / "base.xlsx"
    cell_style_more.BASES[base_name](base)
    if step[0] == "ostyle":  # the object model's route: the same style
        step = ("style", *step[1:])
    _check(tmp_path, path, case, base, [step], platform)
