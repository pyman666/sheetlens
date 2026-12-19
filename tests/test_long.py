"""Deterministic long-table extraction tests."""

from __future__ import annotations

import pytest
from openpyxl import Workbook

from sheetlens import (
    ExtractionFailure,
    LongConfigOverride,
    LongExcelConfig,
    WorkbookReadError,
    apply_long_override,
    compile_config,
    extract_long,
    try_extract_long,
)
from tests.helpers import long_spec, long_workbook_bytes, to_bytes


def test_extract_long_from_declarative_spec():
    config = compile_config("demo-long", long_spec())
    result = extract_long(long_workbook_bytes(), config)
    assert result.via == "python"
    assert result.rows == [
        {"partNo": "DEMO-P001", "date": "2026-01-05", "qty": 120, "note": "正常出库"},
        {"partNo": "DEMO-P002", "date": "2026-01-06", "qty": 1250, "note": None},
        {"partNo": "DEMO-P003", "date": "2026-01-07", "qty": 88, "note": "Excel 日期单元格"},
        {"partNo": "DEMO-P004", "date": "2026-01-08", "qty": 0, "note": "零数量"},
    ]
    assert result.meta["date_report"]["parsed_rows"] == 4
    assert result.meta["date_report"]["unparseable_rows"] == 0


def test_long_override_repairs_header_drift_and_column_rename():
    wb = Workbook()
    ws = wb.active
    ws.title = "Data"
    ws.append(["月度报表"])
    ws.append(["零件号", "业务日期", "数量"])
    ws.append(["P1", "2026-02-01", 3])
    raw = to_bytes(wb)

    config = LongExcelConfig(
        label="drift",
        column_map={"零件号": "partNo", "日期": "date", "数量": "qty"},
        date_column="日期",
        target_date_format="%Y-%m-%d",
        pd_kwargs={"header": 0},
    )
    with pytest.raises(ExtractionFailure):
        try_extract_long(raw, config)

    repaired = apply_long_override(
        config,
        LongConfigOverride(reason="header moved down and date column was renamed", header_row=2, column_rename={"日期": "业务日期"}),
    )
    assert repaired.pd_kwargs["header"] == 1
    assert repaired.header_row == 2
    assert repaired.date_column == "业务日期"

    rows, report = try_extract_long(raw, repaired)
    assert rows == [{"partNo": "P1", "date": "2026-02-01", "qty": 3}]
    assert report.parsed_rows == 1


def test_long_override_validation():
    config = LongExcelConfig(
        column_map={"零件号": "partNo", "日期": "date", "数量": "qty"},
        date_column="日期",
        target_date_format="%Y-%m-%d",
    )
    with pytest.raises(ValueError, match="LongConfigOverride"):
        apply_long_override(config, object())
    with pytest.raises(ValueError, match="must provide"):
        apply_long_override(config, LongConfigOverride(reason="no changes"))
    with pytest.raises(ValueError, match="reason"):
        LongConfigOverride()


def test_long_config_validation():
    with pytest.raises(ValueError, match="column_map must not be empty"):
        LongExcelConfig({}, "date", "%Y-%m-%d")
    with pytest.raises(ValueError, match="date_column"):
        LongExcelConfig({"日期": "date"}, "missing", "%Y-%m-%d")
    with pytest.raises(ValueError, match="usecols"):
        LongExcelConfig({"日期": "date"}, "日期", "%Y-%m-%d", pd_kwargs={"usecols": ["日期"]})
    with pytest.raises(ValueError, match=r"pd_kwargs\['header'\]"):
        LongExcelConfig({"日期": "date"}, "日期", "%Y-%m-%d", pd_kwargs={"header": "0"})
    with pytest.raises(ValueError, match=r"pd_kwargs\['sheet_name'\]"):
        LongExcelConfig({"日期": "date"}, "日期", "%Y-%m-%d", pd_kwargs={"sheet_name": 1.5})
    with pytest.raises(ValueError, match="duplicate output"):
        LongExcelConfig({"a": "date", "b": "date"}, "a", "%Y-%m-%d")


def test_long_override_rejects_rename_collisions_unknown_columns_and_noops():
    config = LongExcelConfig(
        column_map={"日期": "date", "数量": "qty"},
        date_column="日期",
        target_date_format="%Y-%m-%d",
    )
    with pytest.raises(ValueError, match="multiple columns"):
        apply_long_override(
            config,
            LongConfigOverride(reason="collision", column_rename={"日期": "数量"}),
        )
    with pytest.raises(ValueError, match="unknown keys"):
        apply_long_override(
            config,
            LongConfigOverride(reason="stale", column_rename={"不存在": "x"}),
        )
    with pytest.raises(ValueError, match="empty column name"):
        apply_long_override(
            config,
            LongConfigOverride(reason="blank", column_rename={"日期": "  "}),
        )
    with pytest.raises(ValueError, match="at least one effective field"):
        apply_long_override(
            config,
            LongConfigOverride(reason="same header", header_row=1),
        )
    with pytest.raises(ValueError, match="at least one effective field"):
        apply_long_override(
            config,
            LongConfigOverride(reason="same rename", column_rename={"日期": "日期"}),
        )

    renamed = apply_long_override(
        config,
        LongConfigOverride(reason="qty column renamed", column_rename={"数量": "业务数量"}),
    )
    assert list(renamed.column_map) == ["日期", "业务数量"]
    assert renamed.date_column == "日期"


def test_long_unparseable_dates_raise_extraction_failure():
    wb = Workbook()
    ws = wb.active
    ws.append(["零件号", "日期", "数量"])
    ws.append(["P1", "not-a-date", 1])
    raw = to_bytes(wb)
    config = LongExcelConfig(
        column_map={"零件号": "partNo", "日期": "date", "数量": "qty"},
        date_column="日期",
        target_date_format="%Y-%m-%d",
    )
    with pytest.raises(ExtractionFailure) as exc_info:
        try_extract_long(raw, config)
    assert "no cell could be parsed as a date" in exc_info.value.reason
    assert exc_info.value.ctx["total_rows"] == 1
    assert exc_info.value.ctx["unparseable_samples"] == ["'not-a-date'"]


def test_long_corrupt_workbook_raises_workbook_read_error():
    config = LongExcelConfig(
        column_map={"日期": "date"},
        date_column="日期",
        target_date_format="%Y-%m-%d",
    )
    with pytest.raises(WorkbookReadError):
        try_extract_long(b"not an xlsx file", config)
