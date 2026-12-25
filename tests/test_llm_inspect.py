"""Tests for bounded workbook inspection used by LLM prompts."""

from __future__ import annotations

import pytest
from openpyxl import Workbook

from sheetlens.errors import WorkbookReadError
from sheetlens.llm._inspect import MAX_MATCHES, MAX_READ_COLS, MAX_READ_ROWS, MAX_SHEETS, WorkbookInspector
from tests.helpers import long_workbook_bytes, to_bytes


def _inspection_workbook() -> bytes:
    wb = Workbook()
    ws = wb.active
    ws.title = "需求"
    ws.append(["零件号", "隐藏列", "2026-01-05", "2026-01-06"])
    ws.append(["P1", "secret", 10, 20])
    ws.append(["噪音", "hidden-row", 30, 40])
    ws.row_dimensions[3].hidden = True
    ws.column_dimensions["B"].hidden = True
    return to_bytes(wb)


def test_inspector_overview_and_clean_matrix_coordinates():
    raw = _inspection_workbook()
    with WorkbookInspector(raw, layout="wide") as inspector:
        assert inspector.overview == {
            "layout": "wide",
            "sheets": [
                {
                    "index": 1,
                    "name": "需求",
                    "rows": 3,
                    "columns": 4,
                    "hidden_rows": 1,
                    "hidden_columns": 1,
                }
            ],
        }
        assert inspector.layout == "wide"

        clean = inspector.read_rows("需求", 1, 10)
        assert clean["shape"] == [2, 3]
        assert clean["rows"] == [
            {"row": 1, "cells": ["零件号", "2026-01-05", "2026-01-06"]},
            {"row": 2, "cells": ["P1", 10, 20]},
        ]

        raw_view = inspector.read_rows("需求", 1, 10, read_hidden=True)
        assert raw_view["shape"] == [3, 4]
        assert raw_view["rows"][0]["cells"] == ["零件号", "隐藏列", "2026-01-05", "2026-01-06"]
        assert raw_view["rows"][2]["cells"] == ["噪音", "hidden-row", 30, 40]

        assert inspector.find_cells("需求", ["p1"]) == [{"row": 2, "column": 1, "value": "P1"}]
        assert inspector.find_cells("需求", ["hidden"]) == []
        assert inspector.find_cells("需求", ["hidden"], read_hidden=True) == [
            {"row": 3, "column": 2, "value": "hidden-row"}
        ]
        assert inspector.read_rows(1, 2, 1)["rows"] == [{"row": 2, "cells": ["P1", 10, 20]}]


def test_inspector_long_layout_keeps_raw_rows_and_truncates_long_cells():
    raw = long_workbook_bytes()
    with WorkbookInspector(raw, layout="long") as inspector:
        assert inspector.overview["layout"] == "long"
        assert inspector.overview["sheets"][0]["name"] == "出库明细"
        window = inspector.read_rows("出库明细", 1, 2)
        assert window["shape"][0] == 6
        assert window["rows"][0]["cells"][0].startswith("2026年1月物料出库报表")
        assert window["rows"][1]["cells"] == ["零件号", "日期", "数量", "备注"]
        assert inspector.find_cells("出库明细", ["零件"])[0]["row"] == 2
        # read_hidden is ignored for long layout: coordinates stay raw.
        assert inspector.read_rows(1, 1, 1, read_hidden=True)["shape"][0] == 6

    wb = Workbook()
    ws = wb.active
    ws.append(["x" * 200])
    with WorkbookInspector(to_bytes(wb), layout="long") as inspector:
        value = inspector.read_rows(1, 1, 1)["rows"][0]["cells"][0]
        assert len(value) == 163
        assert value.endswith("...")
        assert inspector.find_cells(1, ["x"]) != []


def test_inspector_enforces_bounds_and_rejects_bad_arguments():
    raw = _inspection_workbook()
    with WorkbookInspector(raw, layout="wide") as inspector:
        for args in ((0,), (True,), ("nope",), (99,), ("  ",)):
            with pytest.raises(ValueError, match="sheet"):
                inspector.read_rows(*args)

        for kwargs in (
            {"start_row": 0},
            {"start_row": True},
            {"row_count": 0},
            {"row_count": MAX_READ_ROWS + 1},
            {"row_count": True},
            {"read_hidden": "yes"},
        ):
            with pytest.raises(ValueError):
                inspector.read_rows("需求", **kwargs)

        for keywords in ([], ["a"] * 21, ["a", 1], ["   "], "零件号"):
            with pytest.raises(ValueError):
                inspector.find_cells("需求", keywords)
        with pytest.raises(ValueError, match="read_hidden"):
            inspector.find_cells("需求", ["a"], read_hidden=0)

        inspector.close()
        inspector.close()  # idempotent
        assert inspector._views == {}

    many = Workbook()
    ws = many.active
    for _ in range(3):
        ws.append(["hit"] * (MAX_READ_COLS + 5))
    with WorkbookInspector(to_bytes(many), layout="wide") as inspector:
        window = inspector.read_rows(1, 1, 1)
        assert len(window["rows"][0]["cells"]) == MAX_READ_COLS
        assert len(inspector.find_cells(1, ["hit"])) == MAX_MATCHES


def test_inspector_overview_caps_sheets_and_validates_inputs():
    wb = Workbook()
    first = wb.active
    first.title = "Sheet1"
    first.append(["x"])
    for index in range(2, MAX_SHEETS + 3):
        wb.create_sheet(f"Sheet{index}").append([index])
    with WorkbookInspector(to_bytes(wb), layout="long") as inspector:
        assert len(inspector.overview["sheets"]) == MAX_SHEETS
        assert inspector.overview["omitted_sheets"] == 2
        assert [item["index"] for item in inspector.overview["sheets"]] == list(range(1, 9))

    with pytest.raises(WorkbookReadError, match="inspection"):
        WorkbookInspector(b"not an xlsx", layout="wide")
    with pytest.raises(ValueError, match="layout"):
        WorkbookInspector(_inspection_workbook(), layout="other")  # type: ignore[arg-type]


def test_inspector_counts_hidden_column_spans():
    wb = Workbook()
    ws = wb.active
    ws.append(["A", "B", "C", "D", "E"])
    ws.append([1, 2, 3, 4, 5])
    ws.column_dimensions["B"].hidden = True
    ws.column_dimensions.group("D", "E", hidden=True)
    with WorkbookInspector(to_bytes(wb), layout="wide") as inspector:
        sheet = inspector.overview["sheets"][0]
        assert sheet["hidden_columns"] == 3
        assert sheet["columns"] == 5
        assert inspector.read_rows(1, 1, 1)["shape"] == [2, 2]
        assert inspector.read_rows(1, 1, 1, read_hidden=True)["shape"] == [2, 5]


def test_inspector_loads_workbook_once_and_caches_sheet_matrices(monkeypatch):
    import sheetlens.core as core_module
    import sheetlens.llm._inspect as inspect_module

    original = inspect_module.load_workbook
    calls = []

    def counting(*args, **kwargs):
        calls.append((args, kwargs))
        return original(*args, **kwargs)

    monkeypatch.setattr(inspect_module, "load_workbook", counting)
    monkeypatch.setattr(core_module, "load_workbook", counting)
    raw = _inspection_workbook()
    with WorkbookInspector(raw, layout="wide") as inspector:
        inspector.read_rows("需求", 1, 10)
        inspector.read_rows("需求", 1, 10)
        inspector.read_rows("需求", 1, 10, read_hidden=True)
        inspector.find_cells("需求", ["p1"])
        inspector.find_cells("需求", ["p1"], read_hidden=True)
    assert len(calls) == 1
