"""Tests for the locale-aware Jet filter date formatting."""

from datetime import datetime

import pytest

from outlookctl.utils import jet_date_string

DEC_3 = datetime(2026, 12, 3, 17, 5)


@pytest.mark.parametrize(
    "pattern, expected",
    [
        ("dd/MM/yyyy", "03/12/2026 17:05"),
        ("d/M/yyyy", "3/12/2026 17:05"),
        ("M/d/yyyy", "12/3/2026 17:05"),
        ("MM/dd/yyyy", "12/03/2026 17:05"),
        ("yyyy-MM-dd", "2026-12-03 17:05"),
        ("dd.MM.yy", "03.12.26 17:05"),
        ("dd'/'MM'/'yyyy", "03/12/2026 17:05"),
    ],
)
def test_follows_short_date_pattern(pattern, expected):
    assert jet_date_string(DEC_3, pattern) == expected


def test_midnight_is_24_hour_without_designator():
    assert jet_date_string(datetime(2026, 1, 9), "dd/MM/yyyy") == "09/01/2026 00:00"
