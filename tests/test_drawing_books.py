"""The recordings over workbooks holding charts and drawings are the ones made, and how.

Captures ``chart_change``, ``chart_copy``, ``chart_data_rule``, ``chart_defaults`` and
``drawing_cut`` (``capture/drawing_books.py``): each file unchanged since it was recorded, each
Windows recording made by the job beside it, and that job the one its script writes now.
"""

from __future__ import annotations

import hashlib
import json
import re
from pathlib import Path

import pytest
from capture import chart_change, chart_copy, chart_data_rule, chart_defaults, drawing_cut

TESTS = Path(__file__).parent
WINDOWS = TESTS / "captures" / "drawings" / "windows"
SUITES = {
    s.SUITE: s for s in (chart_change, chart_copy, chart_data_rule, chart_defaults, drawing_cut)
}
SUMS = (TESTS / "files" / "drawings" / "SHA256SUMS").read_text("utf-8")  # as shasum -a 256 writes
PINNED = {name: digest for digest, name in (line.split() for line in SUMS.splitlines())}


def test_every_file_is_pinned():
    held = [
        p for folder in ("captures", "files") for p in (TESTS / folder / "drawings").rglob("*.*")
    ]
    assert {p.relative_to(TESTS).as_posix() for p in held} == set(PINNED)


@pytest.mark.parametrize("name", list(PINNED))
def test_a_recording_is_unchanged(name):
    assert hashlib.sha256((TESTS / name).read_bytes()).hexdigest() == PINNED[name]


@pytest.mark.parametrize("suite", list(SUITES))
def test_the_job_beside_a_recording_made_it_and_is_the_script_s(suite):
    manifest = (WINDOWS / f"{suite}.job.json").read_bytes()
    said = re.findall(
        r"manifest_sha256 ([0-9a-f]{64})", (WINDOWS / f"{suite}.tsv").read_text("utf-8")
    )
    assert said == [hashlib.sha256(manifest).hexdigest()]
    assert json.loads(manifest)["workbooks"] == SUITES[suite].workbooks()


@pytest.mark.parametrize("suite", list(SUITES))
def test_a_recording_holds_the_script_s_cases(suite):
    module = SUITES[suite]
    mac = module.cases() if suite == "chart_defaults" else module.CASES
    windows = module.WINDOWS if suite == "chart_change" else mac
    for path, cases in (
        (WINDOWS.parent / f"{suite}_mac.tsv", mac),
        (WINDOWS / f"{suite}.tsv", windows),
    ):
        lines = path.read_text("utf-8").rstrip("\n").split("\n")
        held = [line.split("\t")[0] for line in lines if not line.startswith(("#", "case\t"))]
        assert list(dict.fromkeys(held)) == list(cases)
