"""Generate synthetic demo workbooks for sheetlens.

All data in these workbooks is fictional and intended only for documentation
and tests.
"""

from __future__ import annotations

from datetime import datetime
from pathlib import Path

from openpyxl import Workbook


def make_long_workbook() -> Workbook:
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
    other.append(["合成数据", "仅为演示"])
    return wb


def make_wide_workbook() -> Workbook:
    wb = Workbook()
    ws = wb.active
    ws.title = "需求"
    ws.append(["零件号", "说明", "2026-01-05", "2026-01-06", "2026-01-07"])
    ws.append(["DEMO-P001", "前轴衬套", 10, 12, 0])
    ws.append(["DEMO-P002", "后减震器", 5, None, 7])
    ws.append([None, "空主键噪音行", 99, 99, 99])
    ws.append(["DEMO-P003", "隐藏行噪音", 88, 88, 88])
    ws.row_dimensions[5].hidden = True
    return wb


def main() -> None:
    root = Path(__file__).resolve().parent
    make_long_workbook().save(root / "demo_long.xlsx")
    make_wide_workbook().save(root / "demo_wide.xlsx")
    print(f"Wrote {root / 'demo_long.xlsx'} and {root / 'demo_wide.xlsx'}")


if __name__ == "__main__":
    main()
