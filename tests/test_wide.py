"""Deterministic wide-table extraction tests."""

from __future__ import annotations

import json
from datetime import datetime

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
    build_clean_matrix,
    compile_config,
    extract_wide,
    try_extract_wide,
    try_extract_wide_from_matrix,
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
    assert result.rows == [{"foo": "P1", "data": [{"date": "foo", "qty": 9}]}]


def test_wide_duplicate_ids_fail_in_flat_and_block_layouts():
    wb = Workbook()
    ws = wb.active
    ws.title = "需求"
    ws.append(["零件号", "说明", "2026-01-05"])
    ws.append(["P1", "件A", 1])
    ws.append(["P1", "件A", 2])
    with pytest.raises(ExtractionFailure) as exc_info:
        try_extract_wide(to_bytes(wb), compile_config("dup-wide", wide_spec()))
    assert "Duplicate id values" in exc_info.value.reason
    assert exc_info.value.repairable is False
    assert exc_info.value.ctx["duplicate_id"] == {"partNo": "P1", "description": "件A"}
    assert exc_info.value.ctx["first_row"] == 2
    assert exc_info.value.ctx["duplicate_row"] == 3

    wb2 = Workbook()
    ws2 = wb2.active
    ws2.title = "车型需求"
    ws2["A1"] = "车型A"
    ws2.merge_cells("A1:D1")
    ws2.append(["零件号", "说明", "2026-03-01", "2026-03-02"])
    ws2.append(["P1", "件A", 10, 20])
    ws2.append(["P1", "件A", 5, None])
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
    with pytest.raises(ExtractionFailure) as block_exc:
        try_extract_wide(to_bytes(wb2), compile_config("dup-block-wide", spec))
    assert "Duplicate id values" in block_exc.value.reason
    assert block_exc.value.ctx["duplicate_id"] == {
        "partNo": "P1",
        "carModel": "车型A",
        "note": "件A",
    }
    assert block_exc.value.ctx["first_row"] == 3
    assert block_exc.value.ctx["duplicate_row"] == 4


def test_wide_date_id_and_dynamic_header_use_same_date_only_iso_format():
    wb = Workbook()
    ws = wb.active
    ws.title = "需求"
    ws.append(["零件号", datetime(2026, 3, 1)])
    ws.append([datetime(2026, 3, 1), 5])
    spec = WideSpec(
        sheet="需求",
        header_row=1,
        var_pattern=r"^2026-\d{2}-\d{2}$",
        fields=[FieldBinding(key="partNo", column="零件号")],
    )
    config = compile_config("date-wide", spec)
    result = extract_wide(to_bytes(wb), config)
    assert result.rows == [{"partNo": "2026-03-01", "data": [{"date": "2026-03-01", "qty": 5}]}]


def test_wide_duplicate_detection_normalizes_date_and_text_ids():
    wb = Workbook()
    ws = wb.active
    ws.title = "需求"
    ws.append(["零件号", "2026-03-01"])
    ws.append([datetime(2026, 3, 1), 1])
    ws.append(["2026-03-01", 2])
    spec = WideSpec(
        sheet="需求",
        header_row=1,
        var_pattern=r"^2026-\d{2}-\d{2}$",
        fields=[FieldBinding(key="partNo", column="零件号")],
    )
    config = compile_config("date-dup-wide", spec)
    with pytest.raises(ExtractionFailure) as exc_info:
        try_extract_wide(to_bytes(wb), config)
    assert exc_info.value.ctx["duplicate_id"] == {"partNo": "2026-03-01"}


def test_try_extract_wide_from_matrix_matches_full_extraction():
    raw = wide_workbook_bytes()
    config = compile_config("matrix-wide", wide_spec())
    matrix = build_clean_matrix(raw, config=config)
    rows, dynamic_count = try_extract_wide_from_matrix(matrix, config)
    assert dynamic_count == 3
    assert rows == extract_wide(raw, config).rows


def test_wide_header_only_table_fails_without_index_error():
    wb = Workbook()
    ws = wb.active
    ws.title = "需求"
    ws.append(["零件号", "说明", "2026-01-05"])
    with pytest.raises(ExtractionFailure, match="Unpivot produced 0 rows"):
        try_extract_wide(to_bytes(wb), compile_config("empty-wide", wide_spec()))


def test_wide_rows_are_json_safe_for_datetime_identifiers():
    wb = Workbook()
    ws = wb.active
    ws.title = "需求"
    ws.append(["零件号", "说明", "2026-01-05"])
    ws.append(["P1", datetime(2026, 1, 6, 8, 30), 3])
    result = extract_wide(to_bytes(wb), compile_config("json-wide", wide_spec()))
    assert result.rows[0]["description"] == "2026-01-06T08:30:00"
    assert type(result.rows[0]["description"]) is str
    assert json.dumps(result.rows, ensure_ascii=False)


def test_wide_block_normalizes_datetime_headers_and_detects_duplicate_var_values():
    wb = Workbook()
    ws = wb.active
    ws.title = "车型需求"
    ws["A1"] = "车型A"
    ws.merge_cells("A1:D1")
    ws.append(["零件号", "说明", datetime(2026, 3, 1), datetime(2026, 3, 2)])
    ws.append(["P1", "件A", 10, 20])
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
    result = extract_wide(to_bytes(wb), compile_config("block-datetime", spec))
    assert result.rows == [
        {
            "partNo": "P1",
            "carModel": "车型A",
            "note": "件A",
            "data": [
                {"date": "2026-03-01", "qty": 10},
                {"date": "2026-03-02", "qty": 20},
            ],
        }
    ]

    wb_dup = Workbook()
    ws_dup = wb_dup.active
    ws_dup.append(["车型", "车型A", "车型B"])
    ws_dup.append(["零件号", "2026-03-01", "2026-03-01"])
    ws_dup.append(["P1", 10, 20])
    spec_unbound = WideSpec(
        sheet=1,
        header_row=2,
        data_start_row=3,
        block={"车型": 1, "date": 2},
        var_pattern=r"^2026-\d{2}-\d{2}$",
        fields=[FieldBinding(key="partNo", column="零件号")],
    )
    with pytest.raises(ExtractionFailure, match="Duplicate dynamic header") as exc_info:
        try_extract_wide(to_bytes(wb_dup), compile_config("block-unbound", spec_unbound))
    assert exc_info.value.ctx["duplicate_var"] == "2026-03-01"


def test_wide_detects_duplicate_id_columns_and_filter_noop_and_bounds():
    wb = Workbook()
    ws = wb.active
    ws.title = "需求"
    ws.append(["零件号", "零件号", "2026-01-05"])
    ws.append(["P1", "P2", 10])
    config = compile_config("dup-id-col", wide_spec(fields=[FieldBinding(key="partNo", column="零件号")]))
    with pytest.raises(ExtractionFailure, match="duplicate configured id columns") as exc_info:
        try_extract_wide(to_bytes(wb), config)
    assert exc_info.value.ctx["duplicate_columns"] == ["零件号"]

    filtered = apply_wide_override(
        config,
        WideConfigOverride(reason="skip first col", col_filter_before=1),
    )
    with pytest.raises(ValueError, match="at least one effective field"):
        apply_wide_override(
            filtered,
            WideConfigOverride(reason="same col_filter_before", col_filter_before=1),
        )
    cleared = apply_wide_override(
        filtered,
        WideConfigOverride(reason="clear col_filter_before", col_filter_before=None),
    )
    assert cleared.excel_config.col_filter.before is None

    out_of_bounds = apply_wide_override(
        config,
        WideConfigOverride(
            reason="out of bounds block marker",
            col_filter_blocks=[{"refer_index": 99, "refer_name": "x"}],
        ),
    )
    with pytest.raises(ExtractionFailure, match="Filter configuration out of bounds"):
        try_extract_wide(wide_workbook_bytes(), out_of_bounds)

    # Non-block duplicate dynamic headers are rejected instead of producing duplicate date points.
    wb_dup_dyn = Workbook()
    ws_dup_dyn = wb_dup_dyn.active
    ws_dup_dyn.title = "需求"
    ws_dup_dyn.append(["零件号", "2026-03-01", "2026-03-01"])
    ws_dup_dyn.append(["P1", 10, 20])
    with pytest.raises(ExtractionFailure, match="duplicate dynamic headers") as dyn_exc:
        try_extract_wide(to_bytes(wb_dup_dyn), config)
    assert dyn_exc.value.ctx["duplicate_dynamic_headers"] == ["2026-03-01"]

    # Stripped id_map keys match trimmed Excel headers, and stripped-key collisions are rejected.
    wb_space = Workbook()
    ws_space = wb_space.active
    ws_space.append(["零件号", "2026-03-01"])
    ws_space.append(["P1", 10])
    cfg_space = WideExcelConfig(
        id_map={" 零件号 ": "partNo"},
        excel_config=ExcelConfig(),
        var_pattern=r"^2026-\d{2}-\d{2}$",
    )
    rows_space, _ = try_extract_wide(to_bytes(wb_space), cfg_space)
    assert rows_space == [{"partNo": "P1", "data": [{"date": "2026-03-01", "qty": 10}]}]

    with pytest.raises(ValueError, match="after stripping whitespace"):
        WideExcelConfig(
            id_map={"零件号": "p1", "零件号 ": "p2"},
            excel_config=ExcelConfig(),
            var_pattern=r"^2026-",
        )

    # Repeated inline id column inside block groups is rejected with an explicit message.
    wb_block_dup_id = Workbook()
    ws_block_dup_id = wb_block_dup_id.active
    ws_block_dup_id.append(["车型A", "车型A", "车型B", "车型B"])
    ws_block_dup_id.append(["零件号", "2026-03-01", "零件号", "2026-03-01"])
    ws_block_dup_id.append(["P1", 10, "P1", 20])
    spec_block_dup_id = WideSpec(
        sheet=1,
        header_row=2,
        data_start_row=3,
        block={"车型": 1, "date": 2},
        var_pattern=r"^2026-\d{2}-\d{2}$",
        fields=[
            FieldBinding(key="partNo", column="零件号"),
            FieldBinding(key="carModel", column="车型"),
        ],
    )
    with pytest.raises(ExtractionFailure, match="inline id columns must appear once") as m1_exc:
        try_extract_wide(to_bytes(wb_block_dup_id), compile_config("block-dup-id", spec_block_dup_id))
    assert m1_exc.value.ctx["duplicate_columns"] == ["零件号"]

    # build_clean_matrix validates that a preloaded PyXL matches config.sheet.
    from sheetlens import PyXL

    wb_multi = Workbook()
    ws1 = wb_multi.active
    ws1.title = "Sheet1"
    ws1.append(["零件号", "2026-03-01"])
    ws2 = wb_multi.create_sheet("Sheet2")
    ws2.append(["零件号", "2026-03-01"])
    raw_multi = to_bytes(wb_multi)
    xl_sheet1 = PyXL(raw_multi, sheet="Sheet1")
    cfg_sheet2 = compile_config("s2", wide_spec(sheet="Sheet2"))
    with pytest.raises(ValueError, match="does not match"):
        build_clean_matrix(raw_multi, config=cfg_sheet2, xl=xl_sheet1)


def test_wide_normalizes_excel_serial_dynamic_headers():
    # 45000 is 2023-03-15 under the 1899-12-30 Excel epoch.
    wb = Workbook()
    ws = wb.active
    ws.title = "需求"
    ws.append(["零件号", 45000, 45001])
    ws.append(["P1", 7, 8])
    spec = WideSpec(
        sheet="需求",
        header_row=1,
        var_pattern=r"^20\d{2}-\d{2}-\d{2}$",
        fields=[FieldBinding(key="partNo", column="零件号")],
    )
    result = extract_wide(to_bytes(wb), compile_config("serial-wide", spec))
    assert result.rows == [
        {
            "partNo": "P1",
            "data": [
                {"date": "2023-03-15", "qty": 7},
                {"date": "2023-03-16", "qty": 8},
            ],
        }
    ]

    # var_header_rows also normalizes serial date cells.
    wb2 = Workbook()
    ws2 = wb2.active
    ws2.append(["组", "W1", "W2"])
    ws2.append(["零件号", 45000, 45001])
    ws2.append(["P1", 3, 4])
    spec2 = WideSpec(
        sheet=1,
        header_row=2,
        data_start_row=3,
        var_header_rows=[1, 2],
        var_pattern=r"^20\d{2}-\d{2}-\d{2}$",
        fields=[FieldBinding(key="partNo", column="零件号")],
    )
    result2 = extract_wide(to_bytes(wb2), compile_config("serial-var-rows", spec2))
    assert result2.rows == [
        {
            "partNo": "P1",
            "data": [
                {"date": "W1/2023-03-15", "qty": 3},
                {"date": "W2/2023-03-16", "qty": 4},
            ],
        }
    ]


def test_wide_trims_string_ids_and_detects_whitespace_duplicates():
    wb = Workbook()
    ws = wb.active
    ws.title = "需求"
    ws.append(["零件号", "2026-01-05"])
    ws.append(["  A01 ", 1])
    ws.append(["A01", 2])
    spec = WideSpec(
        sheet="需求",
        header_row=1,
        var_pattern=r"^20\d{2}-\d{2}-\d{2}$",
        fields=[FieldBinding(key="partNo", column="零件号")],
    )
    with pytest.raises(ExtractionFailure) as exc_info:
        try_extract_wide(to_bytes(wb), compile_config("trim-dup", spec))
    assert exc_info.value.repairable is False
    assert exc_info.value.ctx["duplicate_id"] == {"partNo": "A01"}


def test_wide_reports_skipped_non_numeric_value_cells_in_meta():
    wb = Workbook()
    ws = wb.active
    ws.title = "需求"
    ws.append(["零件号", "2026-01-05", "2026-01-06", "2026-01-07"])
    ws.append(["P1", "abc", 7, "12,34"])
    spec = WideSpec(
        sheet="需求",
        header_row=1,
        var_pattern=r"^20\d{2}-\d{2}-\d{2}$",
        fields=[FieldBinding(key="partNo", column="零件号")],
    )
    result = extract_wide(to_bytes(wb), compile_config("skip-wide", spec))
    assert result.rows == [{"partNo": "P1", "data": [{"date": "2026-01-06", "qty": 7}]}]
    assert result.meta["dynamic_columns"] == 3
    assert result.meta["skipped_cells"] == 2
    assert len(result.meta["skipped_samples"]) == 2


def test_wide_duplicate_id_with_all_null_dynamic_cells_still_fails():
    wb = Workbook()
    ws = wb.active
    ws.title = "需求"
    ws.append(["零件号", "说明", "2026-01-05"])
    ws.append(["P1", "件A", 10])
    ws.append(["P1", "件A", None])
    with pytest.raises(ExtractionFailure) as exc_info:
        try_extract_wide(to_bytes(wb), compile_config("dup-null-row", wide_spec()))
    assert exc_info.value.repairable is False
    assert exc_info.value.ctx["first_row"] == 2
    assert exc_info.value.ctx["duplicate_row"] == 3


def test_wide_block_leaf_row_is_order_independent_and_rejects_duplicate_rows():
    wb = Workbook()
    ws = wb.active
    ws["A1"] = "车型A"
    ws.merge_cells("A1:D1")
    ws.append(["零件号", "说明", "2026-03-01", "2026-03-02"])
    ws.append(["P1", "件A", 10, 20])
    raw = to_bytes(wb)

    spec_asc = WideSpec(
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
    spec_desc = spec_asc.model_copy(update={"block": {"date": 2, "车型": 1}})
    assert (
        extract_wide(raw, compile_config("desc", spec_desc)).rows
        == extract_wide(raw, compile_config("asc", spec_asc)).rows
    )

    with pytest.raises(ValueError, match="must be unique"):
        HeaderConfig(rows=2, row=2, block={"a": 1, "b": 1})
    with pytest.raises(ValueError, match="must be unique"):
        WideConfigOverride(reason="dup block row", block={"a": 1, "b": 1})
    with pytest.raises(ValueError, match="must be unique"):
        WideSpec(
            sheet=1,
            header_row=2,
            data_start_row=3,
            block={"a": 1, "b": 1},
            var_pattern=r"^2026-",
            fields=[FieldBinding(key="partNo", column="零件号")],
        )
    with pytest.raises(TypeError, match="ExcelConfig"):
        WideExcelConfig(id_map={"零件号": "partNo"}, excel_config={}, var_pattern=r"^2026-")  # type: ignore[arg-type]
