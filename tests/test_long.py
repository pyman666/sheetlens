"""Deterministic long-table extraction tests."""

from __future__ import annotations

import json
from datetime import datetime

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
        LongConfigOverride(
            reason="header moved down and date column was renamed", header_row=2, column_rename={"日期": "业务日期"}
        ),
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
    assert exc_info.value.ctx["serial_window"] == {
        "min_serial": 25569,
        "max_serial": 73415,
        "min_date": "1970-01-01",
        "max_date": "2100-12-31",
    }


def test_long_corrupt_workbook_raises_workbook_read_error():
    config = LongExcelConfig(
        column_map={"日期": "date"},
        date_column="日期",
        target_date_format="%Y-%m-%d",
    )
    with pytest.raises(WorkbookReadError):
        try_extract_long(b"not an xlsx file", config)


def test_long_config_rejects_invalid_target_date_format():
    for bad_format in ("%Q", "plain", "%", "2026-%", "   "):
        with pytest.raises(ValueError, match="date_format"):
            LongExcelConfig(
                column_map={"日期": "date"},
                date_column="日期",
                target_date_format=bad_format,
            )


def test_long_rows_are_json_safe_at_output_boundary():
    wb = Workbook()
    ws = wb.active
    ws.append(["零件号", "日期", "数量", "备注"])
    ws.append(["P1", "2026-01-05", 2, datetime(2026, 1, 6, 12, 30)])
    raw = to_bytes(wb)
    config = LongExcelConfig(
        column_map={
            "零件号": "partNo",
            "日期": "date",
            "数量": "qty",
            "备注": "note",
        },
        date_column="日期",
        target_date_format="%Y-%m-%d",
    )
    result = extract_long(raw, config)
    assert result.rows == [
        {
            "partNo": "P1",
            "date": "2026-01-05",
            "qty": 2,
            "note": "2026-01-06T12:30:00",
        }
    ]
    assert type(result.rows[0]["note"]) is str
    assert type(result.rows[0]["qty"]) is int
    assert json.dumps(result.rows, ensure_ascii=False)


def test_long_empty_table_and_missing_columns_raise_extraction_failure():
    config = LongExcelConfig(
        column_map={"日期": "date"},
        date_column="日期",
        target_date_format="%Y-%m-%d",
    )
    empty_raw = to_bytes(Workbook())
    with pytest.raises(ExtractionFailure) as empty_exc:
        try_extract_long(empty_raw, config)
    assert "No data rows" in empty_exc.value.reason
    assert empty_exc.value.ctx["total_rows"] == 0

    wb = Workbook()
    ws = wb.active
    ws.append(["日期"])
    header_only_raw = to_bytes(wb)
    with pytest.raises(ExtractionFailure, match="No data rows"):
        try_extract_long(header_only_raw, config)

    wb2 = Workbook()
    ws2 = wb2.active
    ws2.append(["日期", "数量"])
    ws2.append(["2026-01-05", 1])
    missing_config = LongExcelConfig(
        column_map={"缺失列": "date"},
        date_column="缺失列",
        target_date_format="%Y-%m-%d",
    )
    with pytest.raises(ExtractionFailure) as missing_exc:
        try_extract_long(to_bytes(wb2), missing_config)
    assert "missing configured columns" in missing_exc.value.reason
    assert missing_exc.value.ctx["missing"] == ["缺失列"]
    assert missing_exc.value.ctx["header_row"] == 1


def test_long_detects_duplicate_configured_columns_and_trims_headers():
    wb = Workbook()
    ws = wb.active
    ws.append(["零件号", "日期", "数量", "数量"])
    ws.append(["P1", "2026-01-05", 10, 99])
    config = LongExcelConfig(
        column_map={"零件号": "partNo", "日期": "date", "数量": "qty"},
        date_column="日期",
        target_date_format="%Y-%m-%d",
    )
    with pytest.raises(ExtractionFailure, match="duplicate configured columns") as exc_info:
        try_extract_long(to_bytes(wb), config)
    assert exc_info.value.ctx["duplicate_columns"] == ["数量"]

    wb_trim = Workbook()
    ws_trim = wb_trim.active
    ws_trim.append([" 零件号 ", "日期 ", "数量"])
    ws_trim.append(["P1", "2026-01-05T00:00:00.000", 10])
    rows, report = try_extract_long(to_bytes(wb_trim), config)
    assert rows == [{"partNo": "P1", "date": "2026-01-05", "qty": 10}]
    assert report.parsed_rows == 1


def test_long_detects_duplicate_columns_with_skiprows_and_names_and_rejects_stripped_collision():
    with pytest.raises(ValueError, match="after stripping whitespace"):
        LongExcelConfig(
            column_map={"数量": "q1", "数量 ": "q2", "日期": "date"},
            date_column="日期",
            target_date_format="%Y-%m-%d",
        )

    # skiprows with duplicate configured columns fails instead of taking the first column.
    wb_skip = Workbook()
    ws_skip = wb_skip.active
    ws_skip.append(["banner"])
    ws_skip.append(["零件号", "日期", "数量", "数量"])
    ws_skip.append(["P1", "2026-01-05", 10, 99])
    cfg_skip = LongExcelConfig(
        column_map={"零件号": "partNo", "日期": "date", "数量": "qty"},
        date_column="日期",
        target_date_format="%Y-%m-%d",
        pd_kwargs={"skiprows": 1},
    )
    with pytest.raises(ExtractionFailure, match="duplicate configured columns") as skip_exc:
        try_extract_long(to_bytes(wb_skip), cfg_skip)
    assert skip_exc.value.ctx["duplicate_columns"] == ["数量"]

    # names with duplicate configured columns fails instead of leaking '数量.1' into output rows.
    wb_names = Workbook()
    ws_names = wb_names.active
    ws_names.append(["h1", "h2", "h3", "h4"])
    ws_names.append(["P1", "2026-01-05", 10, 99])
    cfg_names_dup = LongExcelConfig(
        column_map={"零件号": "p", "日期": "d", "数量": "q"},
        date_column="日期",
        target_date_format="%Y-%m-%d",
        pd_kwargs={"header": 0, "names": ["零件号", "日期", "数量", "数量"]},
    )
    with pytest.raises(ExtractionFailure, match="duplicate configured columns") as names_exc:
        try_extract_long(to_bytes(wb_names), cfg_names_dup)
    assert names_exc.value.ctx["duplicate_columns"] == ["数量"]

    # Even if an unconfigured '数量.1' column exists alongside '数量', it is not misclassified
    # as a duplicate when the raw sheet headers are literally '数量' and '数量.1'; and '数量.1'
    # never leaks into output dicts.
    wb_dedup = Workbook()
    ws_dedup = wb_dedup.active
    ws_dedup.append(["零件号", "日期", "数量", "数量.1"])
    ws_dedup.append(["P1", "2026-01-05", 10, 99])
    cfg_plain = LongExcelConfig(
        column_map={"零件号": "p", "日期": "d", "数量": "q"},
        date_column="日期",
        target_date_format="%Y-%m-%d",
    )
    rows_literal, _ = try_extract_long(to_bytes(wb_dedup), cfg_plain)
    assert rows_literal == [{"p": "P1", "d": "2026-01-05", "q": 10}]

    # When only '数量.1' exists on the sheet and '数量' is configured, report '数量' as missing
    # rather than a duplicate column.
    wb_only_dot = Workbook()
    ws_only_dot = wb_only_dot.active
    ws_only_dot.append(["零件号", "日期", "数量.1"])
    ws_only_dot.append(["P1", "2026-01-05", 10])
    with pytest.raises(ExtractionFailure, match="missing configured columns") as miss_exc:
        try_extract_long(to_bytes(wb_only_dot), cfg_plain)
    assert miss_exc.value.ctx["missing"] == ["数量"]

    # When both '数量' and '数量.1' are configured, two duplicate '数量' headers still fail.
    wb_two_qty = Workbook()
    ws_two_qty = wb_two_qty.active
    ws_two_qty.append(["零件号", "日期", "数量", "数量"])
    ws_two_qty.append(["P1", "2026-01-05", 10, 99])
    cfg_both = LongExcelConfig(
        column_map={"零件号": "p", "日期": "d", "数量": "q", "数量.1": "q2"},
        date_column="日期",
        target_date_format="%Y-%m-%d",
    )
    with pytest.raises(ExtractionFailure, match="duplicate configured columns") as r1_exc:
        try_extract_long(to_bytes(wb_two_qty), cfg_both)
    assert r1_exc.value.ctx["duplicate_columns"] == ["数量"]

    # Literal '数量' and '数量.1' headers succeed when both are configured.
    rows_both_literal, _ = try_extract_long(to_bytes(wb_dedup), cfg_both)
    assert rows_both_literal == [{"p": "P1", "d": "2026-01-05", "q": 10, "q2": 99}]

    # Explicit pd_kwargs['names'] with literal '数量' and '数量.1' succeeds.
    cfg_names_literal = LongExcelConfig(
        column_map={"零件号": "p", "日期": "d", "数量": "q"},
        date_column="日期",
        target_date_format="%Y-%m-%d",
        pd_kwargs={"header": 0, "names": ["零件号", "日期", "数量", "数量.1"]},
    )
    rows_names_lit, _ = try_extract_long(to_bytes(wb_names), cfg_names_literal)
    assert rows_names_lit == [{"p": "P1", "d": "2026-01-05", "q": 10}]

    # Configuring only '数量.1' when the sheet has two duplicate '数量' headers reports '数量.1' missing.
    cfg_only_dot = LongExcelConfig(
        column_map={"零件号": "p", "日期": "d", "数量.1": "q2"},
        date_column="日期",
        target_date_format="%Y-%m-%d",
    )
    with pytest.raises(ExtractionFailure, match="missing configured columns") as e1_exc:
        try_extract_long(to_bytes(wb_two_qty), cfg_only_dot)
    assert e1_exc.value.ctx["missing"] == ["数量.1"]

    # List-based skiprows=[0] resolves the true header row and allows literal '数量' + '数量.1'.
    wb_skip_list = Workbook()
    ws_skip_list = wb_skip_list.active
    ws_skip_list.append(["banner"])
    ws_skip_list.append(["零件号", "日期", "数量", "数量.1"])
    ws_skip_list.append(["P1", "2026-01-05", 10, 99])
    cfg_skip_list = LongExcelConfig(
        column_map={"零件号": "p", "日期": "d", "数量": "q"},
        date_column="日期",
        target_date_format="%Y-%m-%d",
        pd_kwargs={"skiprows": [0]},
    )
    rows_skip_list, _ = try_extract_long(to_bytes(wb_skip_list), cfg_skip_list)
    assert rows_skip_list == [{"p": "P1", "d": "2026-01-05", "q": 10}]

    # Generator in pd_kwargs['names'] is materialized once before pandas reads.
    cfg_gen_names = LongExcelConfig(
        column_map={"零件号": "p", "日期": "d", "数量": "q"},
        date_column="日期",
        target_date_format="%Y-%m-%d",
        pd_kwargs={"header": 0, "names": (x for x in ["零件号", "日期", "数量", "数量.1"])},
    )
    rows_gen, _ = try_extract_long(to_bytes(wb_names), cfg_gen_names)
    assert rows_gen == [{"p": "P1", "d": "2026-01-05", "q": 10}]


def test_long_normal_extraction_does_not_open_openpyxl_precheck(monkeypatch):
    import sheetlens.long as long_module

    def fail_load_workbook(*args, **kwargs):
        raise AssertionError("normal long extraction should not call openpyxl.load_workbook")

    monkeypatch.setattr(long_module, "load_workbook", fail_load_workbook)
    config = compile_config("demo-long", long_spec())
    result = extract_long(long_workbook_bytes(), config)
    assert len(result.rows) == 4


def test_long_clears_modern_excel_error_tokens_and_drops_error_only_rows():
    wb = Workbook()
    ws = wb.active
    ws.append(["零件号", "日期", "数量", "备注"])
    ws.append(["P1", "2026-01-05", "#SPILL!", "#CALC!"])
    ws.append(["P2", "2026-01-06", "#VALUE!", "#FIELD!"])
    ws.append(["#REF!", "#UNKNOWN!", "#BUSY!", "#BLOCKED!"])
    raw = to_bytes(wb)
    config = LongExcelConfig(
        column_map={"零件号": "partNo", "日期": "date", "数量": "qty", "备注": "note"},
        date_column="日期",
        target_date_format="%Y-%m-%d",
    )
    result = extract_long(raw, config)
    assert result.rows == [
        {"partNo": "P1", "date": "2026-01-05", "qty": None, "note": None},
        {"partNo": "P2", "date": "2026-01-06", "qty": None, "note": None},
    ]


def test_resolve_header_row_bounds_callable_skiprows():
    from sheetlens.long import _resolve_header_row_1b

    wb = Workbook()
    ws = wb.active
    ws.append(["a"])
    ws.append(["b"])
    cfg = LongExcelConfig(
        column_map={"日期": "date"},
        date_column="日期",
        target_date_format="%Y-%m-%d",
        pd_kwargs={"skiprows": lambda r: True},
    )
    assert _resolve_header_row_1b(ws, cfg) is None


def test_long_config_copies_pd_kwargs():
    raw_kwargs = {"header": 0, "names": (x for x in ["日期"])}
    cfg = LongExcelConfig(
        column_map={"日期": "date"},
        date_column="日期",
        target_date_format="%Y-%m-%d",
        pd_kwargs=raw_kwargs,
    )
    assert cfg.pd_kwargs is not raw_kwargs
    assert not isinstance(raw_kwargs["names"], list)
    assert cfg.pd_kwargs["names"] == ["日期"]

    with pytest.raises(TypeError, match="pd_kwargs"):
        LongExcelConfig(
            column_map={"日期": "date"},
            date_column="日期",
            target_date_format="%Y-%m-%d",
            pd_kwargs=[("header", 0)],  # type: ignore[arg-type]
        )
