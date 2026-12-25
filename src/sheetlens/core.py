"""Workbook reading, merged-cell filling, and filter config.

Turns one Excel sheet into a filtered numpy matrix.
"""

from __future__ import annotations

import io
from functools import cached_property
from typing import Annotated, BinaryIO, Literal

import numpy as np
import pandas as pd
from openpyxl import load_workbook
from openpyxl.utils import column_index_from_string
from openpyxl.workbook.workbook import Workbook
from openpyxl.worksheet.worksheet import Worksheet
from pydantic import BaseModel, ConfigDict, Field, field_validator

from ._validation import validate_block_rows, validate_positive_int, validate_sheet_selector
from .cells import header_text, is_excel_error, is_nullish
from .errors import WorkbookReadError


class FilterBlock(BaseModel):
    """A named content marker used for row/column filtering."""

    model_config = ConfigDict(extra="forbid")

    refer_index: Annotated[int, Field(strict=True, ge=1)] = Field(..., description="1-based row or column index")
    refer_name: str = Field(..., min_length=1)

    @field_validator("refer_name")
    @classmethod
    def _non_blank_name(cls, value: str) -> str:
        if not value.strip():
            raise ValueError("refer_name must not be blank")
        return value

    def indices_mask(self, arr: np.ndarray) -> np.ndarray:
        return np.array(
            [False if is_nullish(val) else (self.refer_name in str(val)) for val in arr],
            dtype=bool,
        )


class FilterConfig(BaseModel):
    """Declarative row/column filter applied before header parsing."""

    model_config = ConfigDict(extra="forbid")

    axis: Literal["row", "column"]
    mode: Literal["skip", "use"] = "skip"
    before: Annotated[int, Field(strict=True, ge=0)] | None = None
    after: Annotated[int, Field(strict=True, ge=0)] | None = None
    positions: list[Annotated[int, Field(strict=True, ge=1)]] | None = None
    blocks: list[FilterBlock] | None = None

    def indices(self, xl: PyXL) -> np.ndarray:
        max_idx = xl.matrix_raw.shape[0 if self.axis == "row" else 1]
        marker_limit = xl.matrix_raw.shape[1 if self.axis == "row" else 0]
        mask = np.zeros(max_idx, dtype=bool)

        if self.before is not None:
            mask[: self.before] = True
        if self.after is not None:
            mask[self.after :] = True
        if self.positions:
            invalid = [position for position in self.positions if position > max_idx]
            if invalid:
                raise ValueError(f"{self.axis} filter positions out of range 1..{max_idx}: {invalid}")
            mask[[p - 1 for p in self.positions]] = True

        if self.blocks:
            mat = xl.matrix_filled
            for block in self.blocks:
                if block.refer_index > marker_limit:
                    raise ValueError(
                        f"{self.axis} filter marker row/column {block.refer_index} is out of range 1..{marker_limit}"
                    )
                idx = block.refer_index - 1
                arr = mat[:, idx] if self.axis == "row" else mat[idx, :]
                mask |= block.indices_mask(arr)

        return np.where(mask)[0] if self.mode == "use" else np.where(~mask)[0]


class HeaderConfig(BaseModel):
    """Where the header starts and how many rows it spans."""

    model_config = ConfigDict(extra="forbid")

    rows: Annotated[int, Field(strict=True, ge=1)] = Field(
        1, description="Number of header rows; data starts after this many rows"
    )
    row: Annotated[int, Field(strict=True, ge=1)] = Field(
        1, description="1-based row containing id column names and dynamic headers"
    )
    block: dict[str, Annotated[int, Field(strict=True, ge=1)]] | None = Field(
        None,
        description="Multi-level header: dimension name -> 1-based row number",
    )

    @field_validator("block")
    @classmethod
    def _validate_block(cls, value: dict[str, int] | None) -> dict[str, int] | None:
        return validate_block_rows(value)


class ExcelConfig(BaseModel):
    """Complete matrix-preprocessing config for a sheet."""

    model_config = ConfigDict(extra="forbid")

    row_filter: FilterConfig = Field(default_factory=lambda: FilterConfig(axis="row"))
    col_filter: FilterConfig = Field(default_factory=lambda: FilterConfig(axis="column"))
    header_config: HeaderConfig = Field(default_factory=lambda: HeaderConfig(rows=1, row=1, block=None))


def _to_stream(file: bytes | bytearray | BinaryIO | str) -> BinaryIO | str:
    if isinstance(file, (bytes, bytearray)):
        return io.BytesIO(file)
    return file


def _matrix_from_worksheet(
    ws: Worksheet,
    *,
    include_merged: bool = False,
) -> tuple[np.ndarray, np.ndarray]:
    """Read a worksheet into a trimmed object ndarray and optional active merged bounds."""
    scan_rows = ws.max_row
    scan_cols = ws.max_column
    raw_cells = getattr(ws, "_cells", None)
    if isinstance(raw_cells, dict) and raw_cells:
        first_key, first_cell = next(iter(raw_cells.items()))
        if isinstance(first_key, tuple) and len(first_key) == 2 and hasattr(first_cell, "value"):
            non_empty_r = 0
            non_empty_c = 0
            for (r_idx, c_idx), cell in raw_cells.items():
                if cell.value is not None:
                    if r_idx > non_empty_r:
                        non_empty_r = r_idx
                    if c_idx > non_empty_c:
                        non_empty_c = c_idx
            scan_rows = non_empty_r
            scan_cols = non_empty_c

    kept_rows: list[tuple[object, ...]] = []
    pending_empty = 0
    max_non_empty_col = 0
    if scan_rows > 0 and scan_cols > 0:
        for row in ws.iter_rows(
            min_row=1,
            max_row=scan_rows,
            min_col=1,
            max_col=scan_cols,
            values_only=True,
        ):
            last_col = 0
            for col_idx in range(len(row), 0, -1):
                if row[col_idx - 1] is not None:
                    last_col = col_idx
                    break
            if last_col > 0:
                if pending_empty:
                    kept_rows.extend([()] * pending_empty)
                    pending_empty = 0
                kept_rows.append(row[:last_col])
                if last_col > max_non_empty_col:
                    max_non_empty_col = last_col
            else:
                pending_empty += 1

    final_rows = len(kept_rows)
    final_cols = max_non_empty_col
    active_bounds: list[tuple[int, int, int, int]] = []
    if include_merged:
        for rng in ws.merged_cells.ranges:
            c1, r1, c2, r2 = rng.bounds
            if r1 <= len(kept_rows) and c1 <= len(kept_rows[r1 - 1]) and kept_rows[r1 - 1][c1 - 1] is not None:
                active_bounds.append((c1, r1, c2, r2))
                if r2 > final_rows:
                    final_rows = r2
                if c2 > final_cols:
                    final_cols = c2

    if final_rows == 0 or final_cols == 0:
        return np.empty((0, 0), dtype=object), np.empty((0, 4), dtype=int)

    if final_rows > len(kept_rows):
        kept_rows.extend([()] * (final_rows - len(kept_rows)))
    padded = [list(row) + [None] * (final_cols - len(row)) for row in kept_rows]
    matrix = np.array(padded, dtype=object)
    bounds = np.array(active_bounds, dtype=int) if active_bounds else np.empty((0, 4), dtype=int)
    return matrix, bounds


def worksheet_hidden_rows_1b(ws: Worksheet, *, max_row: int | None = None) -> set[int]:
    """Return 1-based hidden row numbers within the worksheet's used range."""
    limit = ws.max_row if max_row is None else min(ws.max_row, max_row)
    hidden: set[int] = set()
    for index, dim in ws.row_dimensions.items():
        if not 1 <= index <= limit:
            continue
        if dim.hidden or (dim.height is not None and dim.height <= 0):
            hidden.add(int(index))
    return hidden


def worksheet_hidden_cols_0b(ws: Worksheet, *, max_col: int | None = None) -> set[int]:
    """Return 0-based hidden column indexes within the worksheet's used range.

    Openpyxl stores a hidden column group as a single ColumnDimension whose
    ``min``..``max`` span covers every hidden column; columns outside that
    span (even those after it) remain visible.
    """
    limit = ws.max_column if max_col is None else min(ws.max_column, max_col)
    hidden: set[int] = set()

    for letter, dim in ws.column_dimensions.items():
        if not (dim.hidden or (dim.width is not None and dim.width <= 0)):
            continue
        start = dim.min
        end = dim.max
        if start is None:
            try:
                start = column_index_from_string(letter)
            except ValueError:
                continue
        if end is None:
            end = start
        hidden.update(range(max(1, start), min(end, limit) + 1))

    return {index - 1 for index in hidden if 1 <= index <= limit}


class PyXL:
    """Read a worksheet once into an object ndarray.

    Merged cells, hidden rows/columns, and row fill colors are exposed as
    cached properties so all higher-level engines share one interpretation.

    Pass either ``file`` (loaded with ``data_only=True``) or a preloaded
    ``workbook``. A preloaded workbook must already have been opened with
    ``data_only=True``; otherwise formula cells expose formula text instead of
    cached values.
    """

    def __init__(
        self,
        file: bytes | bytearray | BinaryIO | str | None = None,
        sheet: int | str = 1,
        *,
        workbook: Workbook | None = None,
        max_rows: int | None = None,
        max_cols: int | None = None,
    ):
        validate_sheet_selector(sheet)
        if max_rows is not None:
            validate_positive_int(max_rows, "max_rows")
        if max_cols is not None:
            validate_positive_int(max_cols, "max_cols")
        if workbook is not None and file is not None:
            raise ValueError("Pass either file or workbook to PyXL, not both")
        self._owns_workbook: bool = workbook is None
        self._closed: bool = False
        if workbook is None:
            if file is None:
                raise ValueError("PyXL requires a file source or a preloaded workbook")
            self.wb: Workbook = load_workbook(_to_stream(file), data_only=True)
        else:
            self.wb = workbook
        try:
            if isinstance(sheet, str):
                if sheet not in self.wb.sheetnames:
                    raise ValueError(f"sheet {sheet!r} does not exist; available: {self.wb.sheetnames}")
                self.ws: Worksheet = self.wb[sheet]
            else:
                n = len(self.wb.worksheets)
                if not 1 <= sheet <= n:
                    raise ValueError(f"sheet_index={sheet} out of range (1-based, {n} sheets)")
                self.ws = self.wb.worksheets[sheet - 1]

            if max_rows is not None and self.ws.max_row > max_rows:
                raise WorkbookReadError(
                    f"Sheet {self.ws.title!r} has {self.ws.max_row} rows, exceeding max_rows={max_rows}",
                    ctx={"sheet": self.ws.title, "rows": self.ws.max_row, "max_rows": max_rows},
                )
            if max_cols is not None and self.ws.max_column > max_cols:
                raise WorkbookReadError(
                    f"Sheet {self.ws.title!r} has {self.ws.max_column} columns, exceeding max_cols={max_cols}",
                    ctx={"sheet": self.ws.title, "columns": self.ws.max_column, "max_cols": max_cols},
                )

            self.matrix_raw, self.merged_bounds = _matrix_from_worksheet(self.ws, include_merged=True)
        except Exception:
            self.close()
            raise

    def close(self) -> None:
        """Close the underlying workbook when owned by this instance."""
        if self._owns_workbook and not self._closed:
            self._closed = True
            self.wb.close()

    def __enter__(self) -> PyXL:
        return self

    def __exit__(self, *exc_info: object) -> None:
        self.close()

    @cached_property
    def matrix_filled(self) -> np.ndarray:
        """Copy of the raw matrix with merged-cell values filled into every child cell."""
        mat = self.matrix_raw.copy()
        if self.merged_bounds.size == 0:
            return mat

        min_row = self.merged_bounds[:, 1] - 1
        max_row = self.merged_bounds[:, 3]
        min_col = self.merged_bounds[:, 0] - 1
        max_col = self.merged_bounds[:, 2]

        for i in range(len(self.merged_bounds)):
            val = mat[min_row[i], min_col[i]]
            if val is not None:
                mat[min_row[i] : max_row[i], min_col[i] : max_col[i]] = val
        return mat

    @cached_property
    def hidden_rows_1b(self) -> set[int]:
        """Set of 1-based hidden row numbers."""
        return worksheet_hidden_rows_1b(self.ws, max_row=self.matrix_raw.shape[0])

    @cached_property
    def hidden_cols_0b(self) -> set[int]:
        """Set of 0-based hidden column indexes."""
        return worksheet_hidden_cols_0b(self.ws, max_col=self.matrix_raw.shape[1])

    @cached_property
    def row_fill_rgb_1b(self) -> dict[int, str | None]:
        """1-based row number -> solid fill RGB of column B, or None."""
        ws = self.ws
        raw_cells = getattr(ws, "_cells", None)
        out: dict[int, str | None] = {}
        for r in range(1, self.matrix_raw.shape[0] + 1):
            cell = raw_cells.get((r, 2)) if isinstance(raw_cells, dict) else ws.cell(r, 2)
            fill = getattr(cell, "fill", None) if cell is not None else None
            rgb = None
            if fill is not None and fill.patternType == "solid":
                try:
                    value = fill.fgColor.rgb
                except Exception:
                    value = None
                if isinstance(value, str) and value not in ("00000000", ""):
                    rgb = value
            out[r] = rgb
        return out


class PyExcel:
    """Apply :class:`ExcelConfig` filters and hidden row/column removal."""

    def __init__(self, excel: PyXL, read_hidden: bool = False, config: ExcelConfig | None = None):
        self.xl = excel
        self.read_hidden = read_hidden
        self.config = config

    @cached_property
    def matrix(self) -> np.ndarray:
        if self.config is None:
            return np.empty((0, 0), dtype=object)

        mat = self.xl.matrix_filled.copy()
        row_idx = self.config.row_filter.indices(self.xl)
        col_idx = self.config.col_filter.indices(self.xl)

        if not self.read_hidden:
            row_hidden = np.array([i - 1 for i in self.xl.hidden_rows_1b], dtype=int)
            col_hidden = np.array(sorted(self.xl.hidden_cols_0b), dtype=int)
            row_idx = np.setdiff1d(row_idx, row_hidden)
            col_idx = np.setdiff1d(col_idx, col_hidden)

        mat = mat[np.ix_(row_idx, col_idx)]
        if mat.size:
            mask = np.asarray(np.frompyfunc(is_excel_error, 1, 1)(mat), dtype=bool)
            if mask.any():
                mat[mask] = np.nan
        return mat

    def to_frame(self) -> pd.DataFrame:
        if self.config is None:
            return pd.DataFrame()

        cfg = self.config.header_config
        df = pd.DataFrame(self.matrix[cfg.rows :])
        if not cfg.block:
            df.columns = [header_text(v) or "" for v in self.matrix[cfg.row - 1]]
        else:
            ordered = sorted(cfg.block.items(), key=lambda kv: kv[1])
            names, rows = zip(*ordered, strict=True)
            arrays = [[header_text(v) or "" for v in self.matrix[i - 1]] for i in rows]
            df.columns = pd.MultiIndex.from_arrays(arrays, names=names)
        return df
