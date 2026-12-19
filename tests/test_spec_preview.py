"""Declarative spec, compile, and preview tests."""

from __future__ import annotations

import json

import pytest
from openpyxl import Workbook

from sheetlens import (
    FieldBinding,
    LongExcelConfig,
    LongSpec,
    WideExcelConfig,
    WideSpec,
    compile_config,
    parse_spec,
    preview_spec,
)
from tests.helpers import long_spec, long_workbook_bytes, to_bytes, wide_spec, wide_workbook_bytes


def test_parse_spec_discriminates_and_compiles_long():
    raw_spec = {
        "layout": "long",
        "sheet": 1,
        "header_row": 3,
        "date_key": "eventDate",
        "date_format": "%Y/%m/%d",
        "description": "Synthetic event log",
        "fields": [
            {"key": "partNo", "column": "物料编号", "required": True},
            {"key": "eventDate", "column": "日期"},
            {"key": "qty", "column": "数量", "required": False},
        ],
    }
    spec = parse_spec(json.dumps(raw_spec))
    assert isinstance(spec, LongSpec)
    config = compile_config("Demo.Long-1", spec)
    assert isinstance(config, LongExcelConfig)
    assert config.label == "Demo.Long-1"
    assert config.column_map == {"物料编号": "partNo", "日期": "eventDate", "数量": "qty"}
    assert config.date_column == "日期"
    assert config.date_field == "eventDate"
    assert config.target_date_format == "%Y/%m/%d"
    assert config.pd_kwargs == {"sheet_name": 0, "header": 2}
    assert config.header_row == 3
    assert "Synthetic event log" in config.repair_prompt


def test_parse_spec_discriminates_and_compiles_wide():
    raw_spec = {
        "layout": "wide",
        "sheet": "需求",
        "header_row": 2,
        "data_start_row": 4,
        "var_pattern": r"^2026-\d{2}-\d{2}$",
        "primary_id": "partNo",
        "fields": [
            {"key": "partNo", "column": "零件号"},
            {"key": "description", "column": "说明", "required": False},
        ],
    }
    spec = parse_spec(raw_spec)
    assert isinstance(spec, WideSpec)
    config = compile_config("demo-wide", spec)
    assert isinstance(config, WideExcelConfig)
    assert config.id_map == {"零件号": "partNo", "说明": "description"}
    assert config.primary_id == "零件号"
    assert config.excel_config.header_config.row == 2
    assert config.excel_config.header_config.rows == 3
    assert config.sheet == "需求"
    assert config.var_pattern == r"^2026-\d{2}-\d{2}$"


def test_spec_roundtrip_through_model_dump():
    for spec in (long_spec(), wide_spec()):
        reparsed = parse_spec(spec.model_dump(mode="json"))
        assert reparsed == spec
        binary_roundtrip = parse_spec(spec.model_dump_json())
        assert binary_roundtrip == spec


def test_spec_validation_rules():
    date_binding = FieldBinding(key="date", column="日期")
    part_binding = FieldBinding(key="partNo", column="零件号")

    with pytest.raises(ValueError, match="date_key"):
        LongSpec(fields=[part_binding, FieldBinding(key="qty", column="数量")])
    with pytest.raises(ValueError, match="Output field keys must be unique"):
        LongSpec(fields=[part_binding, FieldBinding(key="partNo", column="物料号"), date_binding])
    with pytest.raises(ValueError, match="Excel column names must be unique"):
        LongSpec(fields=[part_binding, FieldBinding(key="other", column="零件号"), date_binding])
    with pytest.raises(ValueError, match="must start with a letter"):
        LongSpec(fields=[date_binding, FieldBinding(key="bad-key", column="x")])
    with pytest.raises(ValueError, match="reserved"):
        LongSpec(fields=[date_binding, FieldBinding(key="data", column="x")])
    with pytest.raises(ValueError, match="date_format"):
        LongSpec(fields=[date_binding], date_format="%Q")
    with pytest.raises(ValueError, match="sheet index"):
        LongSpec(fields=[date_binding], sheet=0)
    with pytest.raises(ValueError, match="sheet name"):
        LongSpec(fields=[date_binding], sheet="  ")

    with pytest.raises(ValueError, match="var_name/value_name"):
        WideSpec(fields=[part_binding.model_copy(update={"key": "date"})], var_pattern="x")
    with pytest.raises(ValueError, match="var_pattern"):
        WideSpec(fields=[part_binding], var_pattern="[")
    with pytest.raises(ValueError, match="data_start_row"):
        WideSpec(fields=[part_binding], header_row=2, data_start_row=2, var_pattern="x")
    with pytest.raises(ValueError, match="primary_id"):
        WideSpec(fields=[part_binding], primary_id="missing", var_pattern="x")
    with pytest.raises(ValueError, match="inside the header region"):
        WideSpec(fields=[part_binding], header_row=2, data_start_row=3, block={"g": 3}, var_pattern="x")
    with pytest.raises(ValueError, match="var_header_rows"):
        WideSpec(fields=[part_binding], header_row=1, var_header_rows=[2], var_pattern="x")
    with pytest.raises(ValueError, match="var_name and value_name"):
        WideSpec(fields=[part_binding], var_name="same", value_name="same", var_pattern="x")

    with pytest.raises(ValueError):
        parse_spec(
            {
                "layout": "long",
                "fields": [{"key": "date", "column": "日期"}],
                "unknown_field": True,
            }
        )
    with pytest.raises(ValueError):
        compile_config("bad label!", long_spec())


def test_spec_rejects_coerced_controls_and_blank_wide_names():
    date_binding = FieldBinding(key="date", column="日期")
    part_binding = FieldBinding(key="partNo", column="零件号")

    with pytest.raises(ValueError):
        LongSpec(fields=[date_binding], header_row=True)
    with pytest.raises(ValueError):
        LongSpec(fields=[date_binding], header_row="2")
    with pytest.raises(ValueError):
        LongSpec(fields=[date_binding], sheet=True)
    with pytest.raises(ValueError):
        FieldBinding(key="partNo", column="零件号", required="yes")

    with pytest.raises(ValueError):
        WideSpec(fields=[part_binding], header_row=True, var_pattern="x")
    with pytest.raises(ValueError):
        WideSpec(fields=[part_binding], data_start_row=True, var_pattern="x")
    with pytest.raises(ValueError):
        WideSpec(fields=[part_binding], block={"g": True}, var_pattern="x")
    with pytest.raises(ValueError):
        WideSpec(fields=[part_binding], var_header_rows=[True], var_pattern="x")
    with pytest.raises(ValueError):
        WideSpec(fields=[part_binding], read_hidden="true", var_pattern="x")
    with pytest.raises(ValueError, match="must not be blank"):
        WideSpec(fields=[part_binding], var_name="   ", var_pattern="x")
    with pytest.raises(ValueError, match="must not be blank"):
        WideSpec(fields=[part_binding], value_name="  ", var_pattern="x")
    with pytest.raises(ValueError, match="must not be blank"):
        WideSpec(fields=[part_binding], var_pattern="  ")
    with pytest.raises(ValueError, match="cannot come from a block dimension"):
        WideSpec(fields=[part_binding], block={"零件号": 1}, var_pattern="x")


def test_preview_demo_workbooks_ok():
    long_report = preview_spec(long_workbook_bytes(), long_spec(), label="demo-long")
    assert long_report.ok
    assert long_report.layout == "long"
    assert long_report.total_rows == 4
    assert long_report.coverage == {"partNo": 1.0, "date": 1.0, "qty": 1.0, "note": 0.75}
    assert long_report.issues == []
    assert long_report.meta["date_report"]["parsed_rows"] == 4
    assert long_report.sample[0]["partNo"] == "DEMO-P001"

    wide_report = preview_spec(wide_workbook_bytes(), wide_spec(), label="demo-wide")
    assert wide_report.ok
    assert wide_report.layout == "wide"
    assert wide_report.total_rows == 2
    assert wide_report.coverage == {"partNo": 1.0, "description": 1.0}
    assert wide_report.meta["dynamic_columns"] == 3
    assert wide_report.meta["data_points"] == 5
    assert wide_report.sample[0]["data"][0] == {"date": "2026-01-05", "qty": 10}
    assert wide_report.issues == []


def test_preview_required_missing_and_optional_empty():
    wb = Workbook()
    ws = wb.active
    ws.append(["零件号", "日期", "数量", "备注"])
    ws.append(["P1", "2026-01-01", 1, None])
    ws.append([None, "2026-01-02", 2, None])
    raw = to_bytes(wb)
    spec = LongSpec(
        fields=[
            FieldBinding(key="partNo", column="零件号", required=True),
            FieldBinding(key="date", column="日期", required=True),
            FieldBinding(key="qty", column="数量", required=True),
            FieldBinding(key="note", column="备注", required=False),
        ]
    )
    report = preview_spec(raw, spec)
    assert not report.ok
    assert report.total_rows == 2
    assert report.coverage["partNo"] == 0.5
    assert report.coverage["note"] == 0.0
    codes = {issue.code: issue for issue in report.issues}
    assert codes["empty_required_field"].level == "error"
    assert "partNo" in codes["empty_required_field"].message
    assert codes["empty_optional_field"].level == "warning"
    assert codes["empty_optional_field"].code == "empty_optional_field"


def test_preview_reports_unparseable_dates_and_parse_failure():
    wb = Workbook()
    ws = wb.active
    ws.append(["零件号", "日期", "数量"])
    ws.append(["P1", "not-a-date", 1])
    ws.append(["P2", "2026-01-02", 2])
    raw = to_bytes(wb)
    spec = LongSpec(
        fields=[
            FieldBinding(key="partNo", column="零件号"),
            FieldBinding(key="date", column="日期"),
            FieldBinding(key="qty", column="数量"),
        ]
    )
    report = preview_spec(raw, spec)
    assert not report.ok
    assert report.total_rows == 2
    assert any(issue.code == "unparseable_dates" for issue in report.issues)
    assert any(issue.code == "empty_required_field" for issue in report.issues)

    wb2 = Workbook()
    ws2 = wb2.active
    ws2.append(["零件号", "日期", "数量"])
    ws2.append(["P1", "bad", 1])
    failed = preview_spec(to_bytes(wb2), spec)
    assert not failed.ok
    assert failed.total_rows == 0
    assert failed.issues[0].code == "parse_failed"
    assert failed.meta["ctx"]["total_rows"] == 1


def test_preview_wide_non_iso_dynamic_header_warning():
    wb = Workbook()
    ws = wb.active
    ws.append(["零件号", "2026/01/05"])
    ws.append(["P1", 5])
    spec = WideSpec(
        header_row=1,
        var_pattern=r"^2026/",
        fields=[FieldBinding(key="partNo", column="零件号")],
    )
    report = preview_spec(to_bytes(wb), spec)
    assert report.ok
    assert report.total_rows == 1
    assert any(issue.code == "non_iso_dynamic_headers" and issue.level == "warning" for issue in report.issues)


def test_preview_total_row_warning_uses_warning_only():
    wb = Workbook()
    ws = wb.active
    ws.append(["零件号", "日期", "数量"])
    ws.append(["合计", "2026-01-02", 3])
    spec = LongSpec(
        fields=[
            FieldBinding(key="partNo", column="零件号"),
            FieldBinding(key="date", column="日期"),
            FieldBinding(key="qty", column="数量"),
        ]
    )
    report = preview_spec(to_bytes(wb), spec)
    assert report.ok
    assert any(issue.code == "possible_total_rows" and issue.level == "warning" for issue in report.issues)
