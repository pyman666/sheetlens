"""Cell normalization and deterministic date tests."""

from __future__ import annotations

import json
from datetime import date, datetime

import numpy as np
import pandas as pd
import pytest

from sheetlens import (
    clean_cell,
    header_text,
    is_nullish,
    normalize_column,
    parse_cell_date,
    to_id_value,
    to_json_value,
    to_number,
)


def test_nullish_and_clean_cell():
    assert is_nullish(None)
    assert is_nullish(float("nan"))
    assert is_nullish(pd.NaT)
    assert is_nullish("   ")
    for err in (
        "#N/A",
        "#VALUE!",
        "#SPILL!",
        "#CALC!",
        "#FIELD!",
        "#BLOCKED!",
        "#BUSY!",
        "#UNKNOWN!",
        "#CONNECT!",
        "#GETTING_DATA",
    ):
        assert is_nullish(err)
        assert clean_cell(err) is None
        assert to_json_value(err) is None
    assert not is_nullish("0")
    assert not is_nullish(0)
    assert not is_nullish(False)

    assert clean_cell(np.nan) is None
    assert clean_cell(pd.NA) is None
    assert clean_cell("  ") is None
    assert clean_cell(np.int64(7)) == 7
    assert clean_cell("value") == "value"


def test_number_and_id_normalization():
    assert to_number(True) is None
    assert to_number(False) is None
    assert to_number(5.0) == 5
    assert to_number(5.5) == 5.5
    assert to_number(" 1,250 ") == 1250
    assert to_number("-1,250.5") == -1250.5
    assert to_number("+1,000,000") == 1000000
    assert to_number("12,34") is None
    assert to_number("1.234,5") is None
    assert to_number("1,234,56") is None
    assert to_number(",123") is None
    assert to_number("1_000") is None
    assert to_number("12_34") is None
    assert to_number("#SPILL!") is None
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
    assert to_id_value("  A01 ") == "A01"
    assert to_id_value("  A01 ") == to_id_value("A01")
    assert to_id_value("#SPILL!") is None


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
        ("2026-01-05 12:30:00", date(2026, 1, 5)),
        ("2026-01-05T12:30:00", date(2026, 1, 5)),
        ("2026-01-05 12:30:00.000", date(2026, 1, 5)),
        ("2026-01-05T12:30:00.123456Z", date(2026, 1, 5)),
        ("2026-01-05T12:30:00+08:00", date(2026, 1, 5)),
        ("2026/01/05T12:30:00.000", date(2026, 1, 5)),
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
    # Four-digit integers are not valid serial dates.
    assert parse_cell_date(2026).date is None
    assert parse_cell_date(2026.0).date is None
    lower = (date(1970, 1, 1) - date(1899, 12, 30)).days
    assert parse_cell_date(lower - 1).date is None
    assert parse_cell_date(lower).date == date(1970, 1, 1)
    # Values outside the upper bound are rejected.
    upper = (date(2100, 12, 31) - date(1899, 12, 30)).days
    assert parse_cell_date(upper).date == date(2100, 12, 31)
    assert parse_cell_date(upper + 1).date is None


def test_to_json_value_normalizes_timestamps_numpy_and_non_finite_values():
    value = {
        "timestamp": pd.Timestamp("2026-01-05 12:30:00"),
        "midnight": pd.Timestamp("2026-01-05"),
        "numpy_int": np.int64(7),
        "numpy_float": np.float64(1.5),
        "nan": float("nan"),
        "inf": float("inf"),
        "nat": pd.NaT,
        "nested": [np.float64(2.5), pd.Timestamp("2026-02-03"), "note"],
    }
    normalized = to_json_value(value)
    assert normalized == {
        "timestamp": "2026-01-05T12:30:00",
        "midnight": "2026-01-05",
        "numpy_int": 7,
        "numpy_float": 1.5,
        "nan": None,
        "inf": None,
        "nat": None,
        "nested": [2.5, "2026-02-03", "note"],
    }
    assert type(normalized["numpy_int"]) is int
    assert type(normalized["numpy_float"]) is float
    assert json.dumps(normalized, ensure_ascii=False)


def test_normalize_column_reports_ambiguous_day_month_values():
    normalized, report = normalize_column(
        ["05/01/2026", "13/01/2026", "01/13/2026", "01/01/2026"],
        date_column="date",
        target_date_format="%Y-%m-%d",
    )
    assert normalized == ["2026-01-05", "2026-01-13", "2026-01-13", "2026-01-01"]
    assert report.ambiguous_rows == 1
    assert report.ambiguous_samples == ["'05/01/2026'"]


def test_validate_date_format_accepts_iso_shorthand_directives():
    from sheetlens.dates import validate_date_format

    assert validate_date_format("%F") == "%F"
    assert validate_date_format("%F %T") == "%F %T"
