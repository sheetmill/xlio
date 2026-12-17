"""Huge numbers in attributes, the workbooks of a share of their own (``test_numbers``)."""

from __future__ import annotations

import pytest

from tests.test_numbers import check, share
from tests.watchdog import bounded


@pytest.mark.parametrize("name", share(1))
@bounded
def test_huge_numbers_give_a_value_or_a_refusal(name):
    check(name)
