"""Test workbook builders and shared spec helpers."""

from __future__ import annotations

import io
from datetime import datetime

from openpyxl import Workbook

from sheetlens import FieldBinding, LongSpec, WideSpec


def to_bytes(wb: Workbook) -> bytes:
    out = io.BytesIO()
    wb.save(out)
    return out.getvalue()


def long_workbook_bytes() -> bytes:
    wb = Workbook()
    ws = wb.active
    ws.title = "出库明细"
    ws.append(["2026年1月物料出库报表（合成示例）"])
    ws.merge_cells("A1:D1")
    ws.append(["零件号", "日期", "数量", "备注"])
    ws.append(["DEMO-P001", "2026-01-05", 120, "正常出库"])
    ws.append(["DEMO-P002", "2026/01/06", 1250, None])
    ws.append(["DEMO-P003", datetime(2026, 1, 7), 88, "Excel 日期单元格"])
    ws.append(["DEMO-P004", "20260108", 0, "零数量"])
    other = wb.create_sheet("汇总")
    other.append(["说明", "此页不参与抽取"])
    return to_bytes(wb)


def wide_workbook_bytes() -> bytes:
    wb = Workbook()
    ws = wb.active
    ws.title = "需求"
    ws.append(["零件号", "说明", "2026-01-05", "2026-01-06", "2026-01-07"])
    ws.append(["DEMO-P001", "前轴衬套", 10, 12, 0])
    ws.append(["DEMO-P002", "后减震器", 5, None, 7])
    ws.append([None, "空主键噪音行", 99, 99, 99])
    ws.append(["DEMO-P003", "隐藏行噪音", 88, 88, 88])
    ws.row_dimensions[5].hidden = True
    return to_bytes(wb)


def long_spec() -> LongSpec:
    return LongSpec(
        sheet="出库明细",
        header_row=2,
        date_key="date",
        date_format="%Y-%m-%d",
        description="Synthetic monthly material issue report.",
        fields=[
            FieldBinding(key="partNo", column="零件号", label="物料编号", required=True),
            FieldBinding(key="date", column="日期", label="日期", required=True),
            FieldBinding(key="qty", column="数量", label="数量", required=True),
            FieldBinding(key="note", column="备注", label="备注", required=False),
        ],
    )


def wide_spec(**overrides) -> WideSpec:
    data = {
        "sheet": "需求",
        "header_row": 1,
        "var_pattern": r"^20\d{2}-\d{2}-\d{2}$",
        "description": "Synthetic daily demand matrix.",
        "fields": [
            FieldBinding(key="partNo", column="零件号", label="物料编号", required=True),
            FieldBinding(key="description", column="说明", label="说明", required=False),
        ],
    }
    data.update(overrides)
    return WideSpec(**data)
