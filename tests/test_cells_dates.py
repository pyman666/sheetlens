"""Cell normalization and deterministic date tests."""

from __future__ import annotations

from datetime import date, datetime, timedelta

import numpy as np
import pandas as pd
import pytest

from sheetlens import clean_cell, header_text, is_nullish, normalize_column, parse_cell_date, to_id_value, to_number


def test_nullish_and_clean_cell():
    assert is_nullish(None)
    assert is_nullish(float("nan"))
    assert is_nullish(pd.NaT)
    assert is_nullish("   ")
    assert not is_nullish("0")
    assert not is_nullish(0)
    assert not is_nullish(False)

    assert clean_cell(np.nan) is None
    assert clean_cell(pd.NA) is None
    assert clean_cell("  ") is None
    assert clean_cell(np.int64(7)) == 7
    assert clean_cell("value") == "value"


def test_number_and_id_normalization():
    assert to_number(True) == 1
    assert to_number(5.0) == 5
    assert to_number(5.5) == 5.5
    assert to_number(" 1,250 ") == 1250
    assert to_number("3.5") == 3.5
    assert to_number("") is None
    assert to_number("abc") is None
    assert to_number(float("nan")) is None
    assert to_number(float("inf")) is None
    assert to_number(float("-inf")) is None
    assert to_number("nan") is None
    assert to_number("inf") is None
    assert to_number("-Infinity") is None

    assert to_id_value(100.0) == "100"
    assert to_id_value(100) == "100"
    assert to_id_value(1.5) == "1.5"
    assert to_id_value(True) is None
    assert to_id_value(None) is None
    assert to_id_value(float("inf")) is None
    assert to_id_value("P-001") == "P-001"


def test_header_text_normalization():
    assert header_text(datetime(2026, 1, 5)) == "2026-01-05"
    assert header_text(datetime(2026, 1, 5, 13, 30)) == "2026-01-05T13:30:00"
    assert header_text(date(2026, 1, 5)) == "2026-01-05"
    assert header_text("  物料号  ") == "物料号"
    assert header_text("   ") is None


@pytest.mark.parametrize(
    ("value", "expected"),
    [
        (datetime(2026, 1, 5, 12, 30), date(2026, 1, 5)),
        (date(2026, 1, 5), date(2026, 1, 5)),
        ("2026-01-05", date(2026, 1, 5)),
        ("2026/1/5", date(2026, 1, 5)),
        ("2026.01.05", date(2026, 1, 5)),
        ("20260105", date(2026, 1, 5)),
        ("2026年1月5日", date(2026, 1, 5)),
        ("not-a-date", None),
        (None, None),
        ("", None),
        (True, None),
        (0, None),
        (-1, None),
    ],
)
def test_parse_cell_date(value, expected):
    assert parse_cell_date(value).date == expected


def test_parse_excel_serial_dates():
    serial = (date(2026, 1, 5) - date(1899, 12, 30)).days
    parsed = parse_cell_date(serial)
    assert parsed.date == date(2026, 1, 5)
    assert parsed.source_kind == "excel_serial"

    parsed_float = parse_cell_date(float(serial) + 0.5)
    assert parsed_float.date == date(2026, 1, 5)
    assert parsed_float.source_kind == "excel_serial"
    assert parse_cell_date(float("inf")).date is None
    assert parse_cell_date(float("-inf")).date is None


def test_normalize_column_mixed_sources_and_unparseable():
    serial = (date(2026, 1, 5) - date(1899, 12, 30)).days
    values = [datetime(2026, 1, 5), "2026-01-06", serial, "bad"]
    normalized, report = normalize_column(values, date_column="date", target_date_format="%Y/%m/%d")
    assert normalized == ["2026/01/05", "2026/01/06", "2026/01/05", None]
    assert report.total_rows == 4
    assert report.parsed_rows == 3
    assert report.unparseable_rows == 1
    assert "mixed" in report.source_date_format
    assert not report.source_matches_target_format
    assert report.unparseable_samples == ["'bad'"]


def test_normalize_column_exact_format_match():
    normalized, report = normalize_column(
        ["2026-01-05", "2026-01-06"],
        date_column="date",
        target_date_format="%Y-%m-%d",
    )
    assert normalized == ["2026-01-05", "2026-01-06"]
    assert report.source_matches_target_format
    assert report.source_date_format == "%Y-%m-%d"


def test_serial_date_bounds_do_not_treat_small_ints_as_dates():
    assert parse_cell_date(0).date is None
    assert parse_cell_date(-1).date is None
    # A large serial just outside the documented upper bound is rejected.
    upper = (date(2100, 12, 31) - date(1899, 12, 30)).days
    assert parse_cell_date(upper).date == date(2100, 12, 31)
    assert parse_cell_date(upper + 1).date is None
    _ = timedelta  # keep import used for clarity in serial math above
