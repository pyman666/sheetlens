"""Low-level PyXL/PyExcel behavior tests."""

from __future__ import annotations

import io

import numpy as np
import pytest
from openpyxl import Workbook
from openpyxl.styles import PatternFill

from sheetlens import ExcelConfig, FilterBlock, FilterConfig, HeaderConfig, PyExcel, PyXL
from tests.helpers import to_bytes


def test_merged_cells_are_filled_for_filters():
    wb = Workbook()
    ws = wb.active
    ws.title = "Sheet1"
    ws["A1"] = "merged"
    ws.merge_cells("A1:B1")
    ws["C1"] = "keep"
    ws.append(["a", 1, "keep"])
    ws.append(["b", 2, "drop"])
    xl = PyXL(io.BytesIO(to_bytes(wb)), sheet=1)
    assert xl.matrix_raw[0, 0] == "merged"
    assert xl.matrix_raw[0, 1] is None
    assert xl.matrix_filled[0, 0] == "merged"
    assert xl.matrix_filled[0, 1] == "merged"


def test_hidden_rows_and_columns_are_skipped_by_default():
    wb = Workbook()
    ws = wb.active
    ws.title = "Sheet1"
    ws.append(["h1", "h2", "h3"])
    ws.append(["a", 1, 2])
    ws.append(["b", 3, 4])
    ws.row_dimensions[3].hidden = True
    ws.column_dimensions["C"].hidden = True
    raw = to_bytes(wb)

    xl = PyXL(io.BytesIO(raw), sheet=1)
    assert xl.hidden_rows_1b == {3}
    assert xl.hidden_cols_0b == {2}

    config = ExcelConfig(header_config=HeaderConfig(rows=1, row=1))
    filtered = PyExcel(xl, read_hidden=False, config=config)
    assert filtered.matrix.shape == (2, 2)
    assert filtered.matrix[1].tolist() == ["a", 1]

    unfiltered = PyExcel(xl, read_hidden=True, config=config)
    assert unfiltered.matrix.shape == (3, 3)


def test_filter_config_skip_and_use_modes():
    wb = Workbook()
    ws = wb.active
    ws.title = "Sheet1"
    ws.append(["id", "note", "skipme"])
    ws.append(["P1", "x", "skipme"])
    ws.append(["P2", "y", "keep"])
    raw = to_bytes(wb)
    xl = PyXL(io.BytesIO(raw), sheet=1)

    config = ExcelConfig(
        col_filter=FilterConfig(
            axis="column",
            mode="skip",
            blocks=[FilterBlock(refer_index=1, refer_name="skipme")],
        ),
        row_filter=FilterConfig(axis="row", mode="use", positions=[1, 2]),
        header_config=HeaderConfig(rows=1, row=1),
    )
    matrix = PyExcel(xl, config=config).matrix
    assert matrix.shape == (2, 2)
    assert matrix[0].tolist() == ["id", "note"]
    assert matrix[1].tolist() == ["P1", "x"]

    # mode="use" keeps only rows/columns matched by the filter mask.
    config_use = ExcelConfig(
        col_filter=FilterConfig(
            axis="column",
            mode="use",
            blocks=[FilterBlock(refer_index=1, refer_name="skipme")],
        ),
        row_filter=FilterConfig(axis="row", mode="skip", before=2),
        header_config=HeaderConfig(rows=1, row=1),
    )
    matrix_use = PyExcel(xl, config=config_use).matrix
    assert matrix_use.shape == (1, 1)
    assert matrix_use[0].tolist() == ["keep"]


def test_filter_config_rejects_non_positive_and_out_of_range_bounds():
    with pytest.raises(ValueError):
        FilterConfig(axis="row", positions=[0])
    with pytest.raises(ValueError):
        FilterConfig(axis="row", positions=[True])
    with pytest.raises(ValueError):
        FilterConfig(axis="row", before=-1)
    with pytest.raises(ValueError):
        FilterBlock(refer_index=0, refer_name="x")
    with pytest.raises(ValueError, match="refer_name"):
        FilterBlock(refer_index=1, refer_name="  ")
    with pytest.raises(ValueError):
        HeaderConfig(rows=True)
    with pytest.raises(ValueError, match="dimension names"):
        HeaderConfig(block={"  ": 1})

    wb = Workbook()
    ws = wb.active
    ws.append(["id", "note", "skipme"])
    ws.append(["P1", "x", "skipme"])
    ws.append(["P2", "y", "keep"])
    xl = PyXL(io.BytesIO(to_bytes(wb)), sheet=1)

    with pytest.raises(ValueError, match=r"row filter positions out of range 1\.\.3"):
        FilterConfig(axis="row", positions=[4]).indices(xl)
    with pytest.raises(ValueError, match=r"column filter positions out of range 1\.\.3"):
        FilterConfig(axis="column", positions=[4]).indices(xl)
    with pytest.raises(ValueError, match=r"row filter marker row/column 4 is out of range 1\.\.3"):
        FilterConfig(
            axis="row", blocks=[FilterBlock(refer_index=4, refer_name="x")]
        ).indices(xl)
    with pytest.raises(ValueError, match=r"column filter marker row/column 4 is out of range 1\.\.3"):
        FilterConfig(
            axis="column", blocks=[FilterBlock(refer_index=4, refer_name="x")]
        ).indices(xl)


def test_row_fill_rgb_reads_column_b():
    wb = Workbook()
    ws = wb.active
    ws.append(["h1", "h2"])
    ws.append(["a", "b"])
    ws["B2"].fill = PatternFill(fill_type="solid", start_color="FFFF0000", end_color="FFFF0000")
    xl = PyXL(io.BytesIO(to_bytes(wb)), sheet=1)
    fills = xl.row_fill_rgb_1b
    assert fills[1] is None
    assert fills[2] == "FFFF0000"


def test_na_tokens_become_nan():
    wb = Workbook()
    ws = wb.active
    ws.append(["h1", "h2"])
    ws.append(["x", "#N/A"])
    xl = PyXL(io.BytesIO(to_bytes(wb)), sheet=1)
    matrix = PyExcel(xl, config=ExcelConfig(header_config=HeaderConfig())).matrix
    assert isinstance(matrix[1, 1], float) and np.isnan(matrix[1, 1])


def test_to_frame_supports_single_and_block_headers():
    wb = Workbook()
    ws = wb.active
    ws.append(["h1", "h2"])
    ws.append(["a", 1])
    raw = to_bytes(wb)
    xl = PyXL(io.BytesIO(raw), sheet=1)
    frame = PyExcel(xl, config=ExcelConfig(header_config=HeaderConfig(rows=1, row=1))).to_frame()
    assert list(frame.columns) == ["h1", "h2"]
    assert frame.iloc[0].tolist() == ["a", 1]

    wb2 = Workbook()
    ws2 = wb2.active
    ws2.append(["group", "group"])
    ws2.append(["h1", "h2"])
    ws2.append(["a", 1])
    xl2 = PyXL(io.BytesIO(to_bytes(wb2)), sheet=1)
    frame2 = PyExcel(
        xl2,
        config=ExcelConfig(header_config=HeaderConfig(rows=2, row=2, block={"g": 1, "h": 2})),
    ).to_frame()
    assert frame2.columns.tolist() == [("group", "h1"), ("group", "h2")]
