"""High-level dispatcher tests."""

from __future__ import annotations

import pytest

from sheetlens import (
    LongConfigOverride,
    LongExcelConfig,
    WideConfigOverride,
    WideExcelConfig,
    WorkbookReadError,
    apply_override,
    compile_config,
    extract,
    extract_long,
)
from tests.helpers import long_spec, long_workbook_bytes, wide_spec, wide_workbook_bytes


def test_extract_dispatches_on_layout():
    long_result = extract(long_workbook_bytes(), long_spec(), label="api-long")
    assert long_result.via == "python"
    assert (
        long_result.rows
        == extract_long(
            long_workbook_bytes(),
            compile_config("api-long", long_spec()),
        ).rows
    )

    wide_result = extract(wide_workbook_bytes(), wide_spec(), label="api-wide")
    assert wide_result.via == "python"
    assert wide_result.meta == {"dynamic_columns": 3}
    assert [row["partNo"] for row in wide_result.rows] == ["DEMO-P001", "DEMO-P002"]


def test_extract_validates_label_and_workbook():
    with pytest.raises(ValueError, match="label"):
        extract(long_workbook_bytes(), long_spec(), label="bad label!")
    with pytest.raises(WorkbookReadError):
        extract(b"not an xlsx file", long_spec())


def test_apply_override_dispatches_without_mutating_input():
    long_config = compile_config("api-long", long_spec())
    updated_long = apply_override(
        long_config,
        LongConfigOverride(reason="banner pushed the header down", header_row=3),
    )
    assert isinstance(updated_long, LongExcelConfig)
    assert updated_long.header_row == 3
    assert long_config.header_row == 2

    wide_config = compile_config("api-wide", wide_spec())
    updated_wide = apply_override(
        wide_config,
        WideConfigOverride(reason="template needs hidden rows", read_hidden=True),
    )
    assert isinstance(updated_wide, WideExcelConfig)
    assert updated_wide.read_hidden is True
    assert wide_config.read_hidden is False


def test_apply_override_rejects_the_wrong_override_type():
    long_config = compile_config("api-long", long_spec())
    with pytest.raises(ValueError, match="LongConfigOverride"):
        apply_override(
            long_config,
            WideConfigOverride(reason="wide override on a long config", read_hidden=True),
        )
    with pytest.raises(TypeError, match="LongExcelConfig or WideExcelConfig"):
        apply_override(
            object(),  # type: ignore[arg-type]
            WideConfigOverride(reason="unknown config", read_hidden=True),
        )
