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

from .cells import EXCEL_ERRORS, header_text, is_nullish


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
        if value is not None:
            for name in value:
                if not name.strip():
                    raise ValueError("block dimension names must not be empty")
        return value


class ExcelConfig(BaseModel):
    """Complete matrix-preprocessing config for a sheet."""

    model_config = ConfigDict(extra="forbid")

    row_filter: FilterConfig = Field(default_factory=lambda: FilterConfig(axis="row"))
    col_filter: FilterConfig = Field(default_factory=lambda: FilterConfig(axis="column"))
    header_config: HeaderConfig = Field(default_factory=lambda: HeaderConfig(rows=1, row=1, block=None))


NA = EXCEL_ERRORS


def _to_stream(file: bytes | bytearray | BinaryIO | str) -> BinaryIO | str:
    if isinstance(file, (bytes, bytearray)):
        return io.BytesIO(file)
    return file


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
    ):
        if isinstance(sheet, bool) or not isinstance(sheet, (int, str)):
            raise ValueError(f"sheet must be a 1-based index or sheet name, got {sheet!r}")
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

            kept_rows: list[tuple[object, ...]] = []
            pending_empty = 0
            max_non_empty_col = 0
            for row in self.ws.iter_rows(
                min_row=1,
                max_row=self.ws.max_row,
                min_col=1,
                max_col=self.ws.max_column,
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

            ranges = list(self.ws.merged_cells.ranges)
            final_rows = len(kept_rows)
            final_cols = max_non_empty_col
            active_bounds: list[tuple[int, int, int, int]] = []
            for rng in ranges:
                c1, r1, c2, r2 = rng.bounds
                if r1 <= len(kept_rows) and c1 <= len(kept_rows[r1 - 1]) and kept_rows[r1 - 1][c1 - 1] is not None:
                    active_bounds.append((c1, r1, c2, r2))
                    if r2 > final_rows:
                        final_rows = r2
                    if c2 > final_cols:
                        final_cols = c2

            if final_rows == 0 or final_cols == 0:
                self.matrix_raw: np.ndarray = np.empty((0, 0), dtype=object)
                self.merged_bounds = np.empty((0, 4), dtype=int)
            else:
                if final_rows > len(kept_rows):
                    kept_rows.extend([()] * (final_rows - len(kept_rows)))
                padded = [list(row) + [None] * (final_cols - len(row)) for row in kept_rows]
                self.matrix_raw = np.array(padded, dtype=object)
                self.merged_bounds = (
                    np.array(active_bounds, dtype=int) if active_bounds else np.empty((0, 4), dtype=int)
                )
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
        out: dict[int, str | None] = {}
        for r in range(1, self.matrix_raw.shape[0] + 1):
            fill = ws.cell(r, 2).fill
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
            mat[np.isin(mat, list(NA))] = np.nan
        return mat

    def to_frame(self) -> pd.DataFrame:
        if self.config is None:
            return pd.DataFrame()

        cfg = self.config.header_config
        df = pd.DataFrame(self.matrix[cfg.rows :])
        if not cfg.block:
            df.columns = [header_text(v) or "" for v in self.matrix[cfg.row - 1]]
        else:
            names, rows = zip(*cfg.block.items(), strict=True)
            arrays = [[header_text(v) or "" for v in self.matrix[i - 1]] for i in rows]
            df.columns = pd.MultiIndex.from_arrays(arrays, names=names)
        return df
