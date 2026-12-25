"""Bounded workbook inspection for LLM generation prompts."""

from __future__ import annotations

import io
import math
from datetime import date, datetime, time
from typing import Any, Literal

import numpy as np
from openpyxl import load_workbook

from ..cells import is_nullish
from ..core import (
    ExcelConfig,
    PyExcel,
    PyXL,
    worksheet_hidden_cols_0b,
    worksheet_hidden_rows_1b,
)
from ..errors import WorkbookReadError

MAX_SHEETS = 8
MAX_READ_ROWS = 40
MAX_READ_COLS = 30
MAX_MATCHES = 30
MAX_FIND_ROWS = 250
MAX_CELL_CHARS = 160

Layout = Literal["long", "wide"]


def _cell_value(value: Any, *, max_chars: int = MAX_CELL_CHARS) -> Any:
    if is_nullish(value):
        return None
    if isinstance(value, np.generic):
        value = value.item()
    if isinstance(value, (datetime, date, time)):
        return value.isoformat()
    if isinstance(value, bool):
        return value
    if isinstance(value, int):
        return value
    if isinstance(value, float):
        return value if math.isfinite(value) else None
    if isinstance(value, str):
        return value if len(value) <= max_chars else value[:max_chars] + "..."
    return str(value)


def _searchable_text(value: Any) -> str:
    if is_nullish(value):
        return ""
    if isinstance(value, np.generic):
        try:
            value = value.item()
        except (TypeError, ValueError):
            pass
    if isinstance(value, (datetime, date, time)):
        return value.isoformat()
    return str(value)


class WorkbookInspector:
    """Expose bounded sheet metadata, row windows, and cell matches."""

    def __init__(self, raw: bytes, *, layout: Layout):
        if layout not in {"long", "wide"}:
            raise ValueError("layout must be 'long' or 'wide'")
        self.raw = raw
        self.layout: Layout = layout
        self._views: dict[str, PyXL] = {}
        self._matrices: dict[tuple[str, bool], np.ndarray] = {}
        self._book: Any = None
        try:
            book = load_workbook(io.BytesIO(raw), read_only=False, data_only=True)
        except Exception as exc:
            raise WorkbookReadError(f"Failed to read workbook for inspection: {type(exc).__name__}: {exc}") from exc
        try:
            self._sheet_names = list(book.sheetnames)
            sheets: list[dict[str, Any]] = []
            for index, ws in enumerate(book.worksheets[:MAX_SHEETS], 1):
                sheets.append(
                    {
                        "index": index,
                        "name": ws.title,
                        "rows": ws.max_row,
                        "columns": ws.max_column,
                        "hidden_rows": len(worksheet_hidden_rows_1b(ws)),
                        "hidden_columns": len(worksheet_hidden_cols_0b(ws)),
                    }
                )
            self._overview: dict[str, Any] = {"layout": layout, "sheets": sheets}
            if len(book.worksheets) > MAX_SHEETS:
                self._overview["omitted_sheets"] = len(book.worksheets) - MAX_SHEETS
            self._book = book
        except Exception:
            book.close()
            raise

    @property
    def overview(self) -> dict[str, Any]:
        return self._overview

    def __enter__(self) -> WorkbookInspector:
        return self

    def __exit__(self, *exc_info: object) -> None:
        self.close()

    def close(self) -> None:
        self._views.clear()
        self._matrices.clear()
        book, self._book = self._book, None
        if book is not None:
            try:
                book.close()
            except Exception:
                pass

    def _select_sheet(self, sheet: int | str) -> str:
        if isinstance(sheet, bool) or not isinstance(sheet, (int, str)):
            raise ValueError("sheet must be a 1-based index or a sheet name")
        if isinstance(sheet, int):
            if not 1 <= sheet <= len(self._sheet_names):
                raise ValueError(f"sheet index {sheet} is out of range (1-based, {len(self._sheet_names)} sheets)")
            return self._sheet_names[sheet - 1]
        if not sheet.strip():
            raise ValueError("sheet name must not be blank")
        if sheet not in self._sheet_names:
            raise ValueError(f"sheet {sheet!r} does not exist; available: {self._sheet_names}")
        return sheet

    def _view(self, sheet: int | str) -> PyXL:
        name = self._select_sheet(sheet)
        if name not in self._views:
            if self._book is None:
                raise WorkbookReadError("Workbook inspector has been closed")
            try:
                self._views[name] = PyXL(sheet=name, workbook=self._book)
            except Exception as exc:
                raise WorkbookReadError(
                    f"Failed to open sheet {name!r} for inspection: {type(exc).__name__}: {exc}"
                ) from exc
        return self._views[name]

    def _matrix(self, sheet: int | str, *, read_hidden: bool) -> np.ndarray:
        name = self._select_sheet(sheet)
        cache_hidden = read_hidden if self.layout == "wide" else False
        key = (name, cache_hidden)
        if key not in self._matrices:
            view = self._view(name)
            if self.layout == "wide":
                matrix = PyExcel(
                    view,
                    read_hidden=read_hidden,
                    config=ExcelConfig(),
                ).matrix
            else:
                matrix = view.matrix_filled
            self._matrices[key] = matrix
        return self._matrices[key]

    def read_rows(
        self,
        sheet: int | str,
        start_row: int = 1,
        row_count: int = 20,
        read_hidden: bool = False,
    ) -> dict[str, Any]:
        if isinstance(start_row, bool) or not isinstance(start_row, int) or start_row < 1:
            raise ValueError("start_row must be a 1-based positive integer")
        if isinstance(row_count, bool) or not isinstance(row_count, int) or not 1 <= row_count <= MAX_READ_ROWS:
            raise ValueError(f"row_count must be between 1 and {MAX_READ_ROWS}")
        if not isinstance(read_hidden, bool):
            raise ValueError("read_hidden must be a boolean")
        matrix = self._matrix(sheet, read_hidden=read_hidden)
        if matrix.ndim != 2:
            return {"rows": [], "shape": [0, 0]}
        start = start_row - 1
        stop = min(start + row_count, matrix.shape[0])
        cols = min(matrix.shape[1], MAX_READ_COLS)
        rows = [
            {
                "row": r + 1,
                "cells": [_cell_value(matrix[r, c]) for c in range(cols)],
            }
            for r in range(start, stop)
        ]
        return {"rows": rows, "shape": [int(matrix.shape[0]), int(matrix.shape[1])]}

    def find_cells(
        self,
        sheet: int | str,
        keywords: list[str],
        read_hidden: bool = False,
    ) -> list[dict[str, Any]]:
        if not isinstance(keywords, (list, tuple)) or not 1 <= len(keywords) <= 20:
            raise ValueError("keywords must contain between 1 and 20 strings")
        if any(not isinstance(word, str) for word in keywords):
            raise ValueError("keywords must contain only strings")
        lowered = [word.strip().casefold() for word in keywords if word.strip()]
        if not lowered:
            raise ValueError("keywords must contain at least one non-blank string")
        if not isinstance(read_hidden, bool):
            raise ValueError("read_hidden must be a boolean")
        matrix = self._matrix(sheet, read_hidden=read_hidden)
        if matrix.ndim != 2:
            return []
        matches: list[dict[str, Any]] = []
        row_limit = min(matrix.shape[0], MAX_FIND_ROWS)
        col_limit = min(matrix.shape[1], MAX_READ_COLS * 4)
        for r in range(row_limit):
            for c in range(col_limit):
                text = _searchable_text(matrix[r, c])
                if text and any(word in text.casefold() for word in lowered):
                    matches.append(
                        {
                            "row": r + 1,
                            "column": c + 1,
                            "value": text[:120],
                        }
                    )
                    if len(matches) >= MAX_MATCHES:
                        return matches
        return matches
