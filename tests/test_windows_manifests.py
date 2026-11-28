"""Every Windows capture came from the job committed beside it.

Each ``tests/captures/windows/<suite>.tsv`` holds its job's result header, and with it the SHA-256
of the manifest the job ran (``manifest_sha256``) and the job's id. That hash must be the SHA-256
of ``<suite>.job.json`` beside it, and the ids must agree. Needs no development tools, so the
sdist's run checks it too.
"""

from __future__ import annotations

import hashlib
import json
import re
from pathlib import Path

import pytest

WINDOWS = Path(__file__).parent / "captures" / "windows"
CAPTURES = sorted(WINDOWS.glob("*.tsv"))
_HASH = re.compile(r'"manifest_sha256": "([0-9a-f]{64})"')
_JOB_ID = re.compile(r'"job_id": "([^"]+)"')


def test_every_capture_has_its_job() -> None:
    assert len(CAPTURES) >= 5
    assert {p.name.removesuffix(".job.json") for p in WINDOWS.glob("*.job.json")} == {
        p.stem for p in CAPTURES
    }


@pytest.mark.parametrize("path", CAPTURES, ids=lambda p: p.stem)
def test_the_job_beside_the_capture_is_the_one_that_ran(path: Path) -> None:
    text = path.read_text(encoding="utf-8")
    manifest = path.with_suffix(".job.json")
    assert set(_HASH.findall(text)) == {hashlib.sha256(manifest.read_bytes()).hexdigest()}
    job_id = json.loads(manifest.read_text(encoding="utf-8"))["job_id"]
    assert set(_JOB_ID.findall(text)) == {job_id}
