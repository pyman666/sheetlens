"""Low-level workbook reading, merged-cell filling, and filter config.

This module has no knowledge of web frameworks, databases, authentication, or
LLM providers. It turns one Excel sheet into a filtered numpy matrix.
"""

from __future__ import annotations

import io
from functools import cached_property
from typing import Annotated, BinaryIO, Literal

import numpy as np
import pandas as pd
from openpyxl import load_workbook
from openpyxl.utils import get_column_letter
from openpyxl.workbook.workbook import Workbook
from openpyxl.worksheet.worksheet import Worksheet
from pydantic import BaseModel, ConfigDict, Field, field_validator


class FilterBlock(BaseModel):
    """A named content marker used for row/column filtering."""

    model_config = ConfigDict(extra="forbid")

    refer_index: Annotated[int, Field(strict=True, ge=1)] = Field(
        ..., description="1-based row or column index"
    )
    refer_name: str = Field(..., min_length=1)

    @field_validator("refer_name")
    @classmethod
    def _non_blank_name(cls, value: str) -> str:
        if not value.strip():
            raise ValueError("refer_name must not be blank")
        return value

    def indices_mask(self, arr: np.ndarray) -> np.ndarray:
        return np.char.find(arr.astype(str), self.refer_name) >= 0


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
                raise ValueError(
                    f"{self.axis} filter positions out of range 1..{max_idx}: {invalid}"
                )
            mask[[p - 1 for p in self.positions]] = True

        if self.blocks:
            mat = xl.matrix_filled
            for block in self.blocks:
                if block.refer_index > marker_limit:
                    raise ValueError(
                        f"{self.axis} filter marker row/column {block.refer_index} "
                        f"is out of range 1..{marker_limit}"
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
    def _validate_block(
        cls, value: dict[str, int] | None
    ) -> dict[str, int] | None:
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
    header_config: HeaderConfig = Field(default_factory=HeaderConfig)


NA = frozenset({"#N/A", "#VALUE!", "#REF!", "#DIV/0!", "#NAME?", "#NUM!", "#NULL!"})


def _to_stream(file: bytes | bytearray | BinaryIO | str) -> BinaryIO | str:
    if isinstance(file, (bytes, bytearray)):
        return io.BytesIO(file)
    return file


class PyXL:
    """Read a worksheet once into an object ndarray.

    Merged cells, hidden rows/columns, and row fill colors are exposed as
    cached properties so all higher-level engines share one interpretation.
    """

    def __init__(self, file: bytes | bytearray | BinaryIO | str, sheet: int | str = 1):
        if isinstance(sheet, bool) or not isinstance(sheet, (int, str)):
            raise ValueError(f"sheet must be a 1-based index or sheet name, got {sheet!r}")
        self.wb: Workbook = load_workbook(_to_stream(file), data_only=True)
        if isinstance(sheet, str):
            if sheet not in self.wb.sheetnames:
                raise ValueError(f"sheet {sheet!r} does not exist; available: {self.wb.sheetnames}")
            self.ws: Worksheet = self.wb[sheet]
        else:
            n = len(self.wb.worksheets)
            if not 1 <= sheet <= n:
                raise ValueError(f"sheet_index={sheet} out of range (1-based, {n} sheets)")
            self.ws = self.wb.worksheets[sheet - 1]

        self.matrix_raw: np.ndarray = np.array(
            list(
                self.ws.iter_rows(
                    min_row=1,
                    max_row=self.ws.max_row,
                    min_col=1,
                    max_col=self.ws.max_column,
                    values_only=True,
                )
            ),
            dtype=object,
        )

        ranges = list(self.ws.merged_cells.ranges)
        self.merged_bounds = (
            np.array([rng.bounds for rng in ranges], dtype=int)
            if ranges
            else np.empty((0, 4), dtype=int)
        )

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
        return {
            i
            for i, dim in self.ws.row_dimensions.items()
            if dim.hidden or (dim.height is not None and dim.height <= 0)
        }

    @cached_property
    def hidden_cols_0b(self) -> set[int]:
        """Set of 0-based hidden column indexes, preserving column-dimension inheritance."""
        ws = self.ws
        max_col = ws.max_column
        default_width = ws.sheet_format.defaultColWidth

        visible = np.ones(max_col, dtype=bool)
        width = default_width
        hidden = False

        for i in range(1, max_col + 1):
            letter = get_column_letter(i)
            dim = ws.column_dimensions.get(letter)
            if dim is not None:
                if dim.width is not None:
                    width = dim.width
                if dim.hidden is not None:
                    hidden = dim.hidden
            if hidden or (width is not None and width <= 0):
                visible[i - 1] = False

        return set(np.where(~visible)[0].tolist())

    @cached_property
    def row_fill_rgb_1b(self) -> dict[int, str | None]:
        """1-based row number -> solid fill RGB of column B, or None."""
        ws = self.ws
        out: dict[int, str | None] = {}
        for r in range(1, ws.max_row + 1):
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
        mat[np.isin(mat, list(NA))] = np.nan
        return mat

    def to_frame(self) -> pd.DataFrame:
        if self.config is None:
            return pd.DataFrame()

        cfg = self.config.header_config
        df = pd.DataFrame(self.matrix[cfg.rows :])
        if not cfg.block:
            df.columns = self.matrix[cfg.row - 1].astype(str)
        else:
            names, rows = zip(*cfg.block.items(), strict=True)
            df.columns = pd.MultiIndex.from_arrays(
                self.matrix[[i - 1 for i in rows]],
                names=names,
            )
            df.columns = df.columns.map(lambda x: tuple(map(str, x)))
        return df
