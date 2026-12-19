"""Deterministic wide-table extraction tests."""

from __future__ import annotations

import pytest
from openpyxl import Workbook

from sheetlens import (
    ExcelConfig,
    ExtractionFailure,
    FieldBinding,
    HeaderConfig,
    WideConfigOverride,
    WideExcelConfig,
    WideSpec,
    apply_wide_override,
    compile_config,
    extract_wide,
    try_extract_wide,
)
from tests.helpers import to_bytes, wide_spec, wide_workbook_bytes


def test_extract_wide_skips_hidden_rows_and_blank_primary_ids():
    config = compile_config("demo-wide", wide_spec())
    result = extract_wide(wide_workbook_bytes(), config)
    assert result.via == "python"
    assert result.meta == {"dynamic_columns": 3}
    assert result.rows == [
        {
            "partNo": "DEMO-P001",
            "description": "前轴衬套",
            "data": [
                {"date": "2026-01-05", "qty": 10},
                {"date": "2026-01-06", "qty": 12},
                {"date": "2026-01-07", "qty": 0},
            ],
        },
        {
            "partNo": "DEMO-P002",
            "description": "后减震器",
            "data": [
                {"date": "2026-01-05", "qty": 5},
                {"date": "2026-01-07", "qty": 7},
            ],
        },
    ]


def test_extract_wide_can_read_hidden_rows_when_requested():
    config = compile_config("demo-wide-hidden", wide_spec(read_hidden=True))
    result = extract_wide(wide_workbook_bytes(), config)
    assert [row["partNo"] for row in result.rows] == ["DEMO-P001", "DEMO-P002", "DEMO-P003"]
    hidden = result.rows[2]
    assert hidden["description"] == "隐藏行噪音"
    assert hidden["data"] == [
        {"date": "2026-01-05", "qty": 88},
        {"date": "2026-01-06", "qty": 88},
        {"date": "2026-01-07", "qty": 88},
    ]


def test_wide_multi_level_block_header_with_merged_group_row():
    wb = Workbook()
    ws = wb.active
    ws.title = "车型需求"
    ws["A1"] = "车型A"
    ws.merge_cells("A1:D1")
    ws.append(["零件号", "说明", "2026-03-01", "2026-03-02"])
    ws.append(["P1", "件A", 10, 20])
    ws.append(["P2", "件B", 5, None])
    raw = to_bytes(wb)

    spec = WideSpec(
        sheet=1,
        header_row=2,
        data_start_row=3,
        block={"车型": 1, "date": 2},
        var_pattern=r"^2026-\d{2}-\d{2}$",
        fields=[
            FieldBinding(key="partNo", column="零件号"),
            FieldBinding(key="carModel", column="车型"),
            FieldBinding(key="note", column="说明", required=False),
        ],
    )
    config = compile_config("block-wide", spec)
    assert config.excel_config.header_config.block == {"车型": 1, "date": 2}
    result = extract_wide(raw, config)
    assert result.rows == [
        {
            "partNo": "P1",
            "carModel": "车型A",
            "note": "件A",
            "data": [
                {"date": "2026-03-01", "qty": 10},
                {"date": "2026-03-02", "qty": 20},
            ],
        },
        {
            "partNo": "P2",
            "carModel": "车型A",
            "note": "件B",
            "data": [{"date": "2026-03-01", "qty": 5}],
        },
    ]


def test_wide_var_header_rows_concatenate_value_headers():
    wb = Workbook()
    ws = wb.active
    ws.append(["批次", "批次", "周A", "周B"])
    ws.append(["零件号", "说明", "2026-04-01", "2026-04-02"])
    ws.append(["P1", "件A", 1, 2])
    raw = to_bytes(wb)

    spec = WideSpec(
        sheet=1,
        header_row=2,
        data_start_row=3,
        var_header_rows=[1, 2],
        var_pattern=r"^2026-\d{2}-\d{2}$",
        fields=[FieldBinding(key="partNo", column="零件号")],
    )
    result = extract_wide(raw, compile_config("var-rows", spec))
    assert result.rows == [
        {
            "partNo": "P1",
            "data": [
                {"date": "周A/2026-04-01", "qty": 1},
                {"date": "周B/2026-04-02", "qty": 2},
            ],
        }
    ]


def test_apply_wide_override_changes_structure_only():
    config = compile_config("demo-wide", wide_spec())
    override = WideConfigOverride(
        reason="template now exposes a hidden row and renamed id column",
        read_hidden=True,
        var_pattern=r"^2026-",
        id_rename={"零件号": "物料号"},
        col_filter_before=1,
    )
    updated = apply_wide_override(config, override)
    assert updated is not config
    assert updated.read_hidden is True
    assert updated.var_pattern == r"^2026-"
    assert list(updated.id_map) == ["物料号", "说明"]
    assert updated.primary_id == "物料号"
    assert updated.excel_config.col_filter.before == 1
    assert updated.excel_config.col_filter.axis == "column"
    # The original config is not mutated.
    assert config.read_hidden is False
    assert list(config.id_map) == ["零件号", "说明"]


def test_apply_wide_override_validation():
    config = compile_config("demo-wide", wide_spec())
    with pytest.raises(ValueError, match="WideConfigOverride"):
        apply_wide_override(config, object())
    with pytest.raises(ValueError, match="at least one effective field"):
        apply_wide_override(config, WideConfigOverride(reason="nothing changes"))
    with pytest.raises(ValueError, match="reason"):
        WideConfigOverride()


def test_wide_missing_id_column_fails_with_context():
    wb = Workbook()
    ws = wb.active
    ws.title = "需求"
    ws.append(["物料号", "说明", "2026-01-01"])
    ws.append(["P1", "件A", 10])
    raw = to_bytes(wb)
    with pytest.raises(ExtractionFailure) as exc_info:
        try_extract_wide(raw, compile_config("missing-id", wide_spec()))
    assert "missing configured id columns" in exc_info.value.reason
    assert exc_info.value.ctx["missing"] == ["零件号"]
    assert "物料号" in exc_info.value.ctx["actual_columns"]


def test_wide_no_dynamic_columns_fails_with_context():
    wb = Workbook()
    ws = wb.active
    ws.title = "需求"
    ws.append(["零件号", "说明"])
    ws.append(["P1", "件A"])
    raw = to_bytes(wb)
    with pytest.raises(ExtractionFailure) as exc_info:
        try_extract_wide(raw, compile_config("no-dynamic", wide_spec()))
    assert "no header matching" in exc_info.value.reason
    assert "零件号" in exc_info.value.ctx["candidate_columns"]


def test_wide_all_non_numeric_cells_fails():
    wb = Workbook()
    ws = wb.active
    ws.title = "需求"
    ws.append(["零件号", "说明", "2026-01-01"])
    ws.append(["P1", "件A", "not-a-number"])
    raw = to_bytes(wb)
    with pytest.raises(ExtractionFailure, match="Unpivot produced 0 rows"):
        try_extract_wide(raw, compile_config("non-numeric", wide_spec()))


def test_wide_config_validation():
    base = dict(id_map={"零件号": "partNo"}, excel_config=ExcelConfig(), var_pattern=r"^2026-")
    with pytest.raises(ValueError, match="id_map must not be empty"):
        WideExcelConfig(**{**base, "id_map": {}})
    with pytest.raises(ValueError, match="must be unique"):
        WideExcelConfig(**{**base, "id_map": {"a": "same", "b": "same"}})
    with pytest.raises(ValueError, match="primary_id"):
        WideExcelConfig(**base, primary_id="missing")
    with pytest.raises(ValueError, match="var_pattern"):
        WideExcelConfig(**{**base, "var_pattern": "[bad"})
    with pytest.raises(ValueError, match="var_header_rows"):
        WideExcelConfig(**base, var_header_rows=[])
    with pytest.raises(ValueError, match="var_header_rows elements"):
        WideExcelConfig(**base, var_header_rows=[0])
    with pytest.raises(ValueError, match="must not be blank"):
        WideExcelConfig(**base, var_name="  ")
    with pytest.raises(ValueError, match="sheet index"):
        WideExcelConfig(**base, sheet=0)
    with pytest.raises(ValueError, match="sheet name"):
        WideExcelConfig(**base, sheet="   ")
    with pytest.raises(ValueError, match="label"):
        WideExcelConfig(**base, label="  ")


def test_wide_override_id_rename_collision_and_unknown_keys():
    config = compile_config("demo-wide", wide_spec())
    with pytest.raises(ValueError, match="multiple columns"):
        apply_wide_override(
            config,
            WideConfigOverride(
                reason="collapse both ids into one name",
                id_rename={"零件号": "说明", "说明": "说明"},
            ),
        )
    with pytest.raises(ValueError, match="unknown keys"):
        apply_wide_override(
            config,
            WideConfigOverride(reason="stale rename", id_rename={"不存在": "x"}),
        )
    with pytest.raises(ValueError, match="empty column name"):
        apply_wide_override(
            config,
            WideConfigOverride(reason="blank rename", id_rename={"零件号": "  "}),
        )
    with pytest.raises(ValueError, match="at least one effective field"):
        apply_wide_override(
            config,
            WideConfigOverride(reason="no-op rename", id_rename={"零件号": "零件号"}),
        )


def test_wide_override_filters_and_header_blocks_are_validated():
    config = compile_config("demo-wide", wide_spec())
    updated = apply_wide_override(
        config,
        WideConfigOverride(
            reason="add block header and marker filters",
            header_row=2,
            header_rows=2,
            block={"g": 1, "h": 2},
            col_filter_blocks=[{"refer_index": 1, "refer_name": "keep"}],
            row_filter_blocks=[{"refer_index": 1, "refer_name": "skip"}],
        ),
    )
    header = updated.excel_config.header_config
    assert (header.row, header.rows, header.block) == (2, 2, {"g": 1, "h": 2})
    assert updated.excel_config.col_filter.blocks is not None
    assert updated.excel_config.col_filter.blocks[0].refer_name == "keep"
    assert updated.excel_config.row_filter.blocks is not None
    assert updated.excel_config.row_filter.blocks[0].refer_name == "skip"

    with pytest.raises(ValueError):
        WideConfigOverride(reason="negative bound", col_filter_before=-1)
    with pytest.raises(ValueError):
        WideConfigOverride(reason="bool bound", row_filter_after=True)
    with pytest.raises(ValueError):
        WideConfigOverride(reason="bad block marker", col_filter_blocks=[{"refer_index": 0, "refer_name": "x"}])
    with pytest.raises(ValueError):
        WideConfigOverride(reason="empty rows", var_header_rows=[])


def test_wide_id_output_name_colliding_with_dynamic_header_keeps_values():
    wb = Workbook()
    ws = wb.active
    ws.append(["零件号", "foo"])
    ws.append(["P1", 9])
    config = WideExcelConfig(
        label="collision",
        id_map={"零件号": "foo"},
        excel_config=ExcelConfig(header_config=HeaderConfig(rows=1, row=1)),
        var_pattern=r"^foo$",
    )
    result = extract_wide(to_bytes(wb), config)
    assert result.rows == [
        {"foo": "P1", "data": [{"date": "foo", "qty": 9}]}
    ]
