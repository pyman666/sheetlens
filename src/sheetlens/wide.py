"""Deterministic wide-table (unpivot) extraction.

A wide workbook has one row per business identifier and dynamic date columns.
The engine filters rows/columns, removes hidden rows/columns by default,
unpivots dynamic columns into a ``data`` list, and performs zero LLM calls.
"""

from __future__ import annotations

import io
import re
from collections import Counter
from dataclasses import dataclass, replace
from typing import Annotated, Any

import numpy as np
import pandas as pd
from pydantic import Field, field_validator

from ._mapping import rename_mapping, validate_mapping
from .cells import header_text, is_nullish, to_id_value, to_number
from .core import ExcelConfig, FilterBlock, FilterConfig, HeaderConfig, PyExcel, PyXL
from .errors import ExtractionFailure, WorkbookReadError
from .models import ExtractionResult
from .overrides import ConfigOverride

_PositiveInt = Annotated[int, Field(strict=True, ge=1)]
_NonNegativeInt = Annotated[int, Field(strict=True, ge=0)]


class WideConfigOverride(ConfigOverride):
    """Structural delta for a wide-table config.

    Template layouts can drift by one row, change a dynamic-column regex, or
    rename id columns. Overrides change only structure, never output semantics.
    """

    header_row: _PositiveInt | None = Field(
        None, description="1-based header row inside the clean matrix"
    )
    header_rows: _PositiveInt | None = Field(
        None, description="Total header row count (overrides header_config.rows)"
    )
    block: dict[str, _PositiveInt] | None = Field(
        None,
        description="Multi-level header: dimension name -> 1-based clean-matrix row",
    )
    var_pattern: str | None = Field(
        None, min_length=1, description="Regex matching dynamic column headers"
    )
    var_header_rows: list[_PositiveInt] | None = Field(
        None, description="1-based clean-matrix rows concatenated to form var_value"
    )
    read_hidden: bool | None = Field(
        None, strict=True, description="Whether hidden rows/columns are read"
    )
    id_rename: dict[str, str] | None = Field(
        None, description="Mapping {expected id column: actual id column}"
    )
    col_filter_before: _NonNegativeInt | None = Field(None, description="Override col_filter.before")
    col_filter_after: _NonNegativeInt | None = Field(None, description="Override col_filter.after")
    col_filter_blocks: list[FilterBlock] | None = Field(
        None, description="Override col_filter.blocks"
    )
    row_filter_before: _NonNegativeInt | None = Field(None, description="Override row_filter.before")
    row_filter_after: _NonNegativeInt | None = Field(None, description="Override row_filter.after")
    row_filter_blocks: list[FilterBlock] | None = Field(
        None, description="Override row_filter.blocks"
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

    @field_validator("var_pattern")
    @classmethod
    def _validate_var_pattern(cls, value: str | None) -> str | None:
        if value is not None and not value.strip():
            raise ValueError("var_pattern must not be blank")
        return value

    @field_validator("var_header_rows")
    @classmethod
    def _validate_var_header_rows(cls, value: list[int] | None) -> list[int] | None:
        if value is not None and not value:
            raise ValueError("var_header_rows must be None or a non-empty list")
        return value


def _rebuild_filter(
    cf: FilterConfig,
    *,
    before: int | None,
    after: int | None,
    blocks: list[FilterBlock] | None,
) -> FilterConfig:
    kw: dict[str, Any] = {"axis": cf.axis, "mode": cf.mode}
    if cf.before is not None or before is not None:
        kw["before"] = before if before is not None else cf.before
    if cf.after is not None or after is not None:
        kw["after"] = after if after is not None else cf.after
    if cf.positions is not None:
        kw["positions"] = cf.positions
    if blocks is not None:
        kw["blocks"] = [
            block if isinstance(block, FilterBlock) else FilterBlock.model_validate(block)
            for block in blocks
        ]
    elif cf.blocks is not None:
        kw["blocks"] = cf.blocks
    return FilterConfig(**kw)


@dataclass
class WideExcelConfig:
    """Complete config for extracting one wide-table sheet.

    Args:
        id_map: {Excel column name -> JSON id field name}. Values must be unique.
        excel_config: Filter and header configuration.
        var_pattern: Regex matched against each non-id header cell to identify
            dynamic value columns.
        label: Diagnostic label for the config/source.
        var_name: Output key used for the dynamic header value inside each
            ``data`` entry (default ``"date"``).
        value_name: Output key used for the numeric cell value inside each
            ``data`` entry (default ``"qty"``).
        var_header_rows: Clean-matrix 1-based rows concatenated to build
            ``var_value``. Defaults to the main header row.
        primary_id: An ``id_map`` key; rows with a blank value in this column
            are skipped as noise. Defaults to the first id column.
        description: Optional prose description carried by the caller.
        repair_prompt: Optional extra instruction carried by the caller.
        sheet: 1-based sheet index or sheet name.
        read_hidden: Whether to include hidden rows/columns (default False).
    """

    id_map: dict[str, str]
    excel_config: ExcelConfig
    var_pattern: str
    label: str = "default"
    var_name: str = "date"
    value_name: str = "qty"
    var_header_rows: list[int] | None = None
    primary_id: str | None = None
    description: str = ""
    repair_prompt: str = ""
    sheet: int | str = 1
    read_hidden: bool = False

    def __post_init__(self) -> None:
        if not self.label.strip():
            raise ValueError("label must not be empty")
        validate_mapping(self.id_map, what="id_map")
        if not self.var_name.strip() or not self.value_name.strip():
            raise ValueError("var_name and value_name must not be blank")
        if self.var_name == self.value_name:
            raise ValueError("var_name and value_name must differ")
        repeats = [v for v, count in Counter(self.id_map.values()).items() if count > 1]
        if repeats:
            raise ValueError(f"id_map output values must be unique; duplicates: {repeats}")
        if self.primary_id is None:
            self.primary_id = next(iter(self.id_map))
        elif self.primary_id not in self.id_map:
            raise ValueError(
                f"primary_id={self.primary_id!r} must be a key of id_map; keys={list(self.id_map)}"
            )
        try:
            self._var_re = re.compile(self.var_pattern)
        except re.error as exc:
            raise ValueError(f"var_pattern is not a valid regex: {self.var_pattern!r} ({exc})") from exc
        header = self.excel_config.header_config
        if header.row > header.rows:
            raise ValueError(
                f"header_config.row={header.row} must not exceed header_config.rows={header.rows}"
            )
        if header.block:
            invalid_block = {
                name: row for name, row in header.block.items() if row < 1 or row > header.rows
            }
            if invalid_block:
                raise ValueError(
                    f"header_config.block rows must be within 1..{header.rows}: {invalid_block}"
                )
            if self.primary_id in header.block:
                raise ValueError(
                    f"primary_id={self.primary_id!r} cannot come from a block dimension; "
                    "use an inline id column"
                )
        if self.var_header_rows is not None:
            if not self.var_header_rows:
                raise ValueError("var_header_rows must be None (default) or a non-empty list")
            for row in self.var_header_rows:
                if isinstance(row, bool) or not isinstance(row, int) or row < 1:
                    raise ValueError(
                        f"var_header_rows elements must be >=1 ints, got {self.var_header_rows!r}"
                    )
                if row > header.rows:
                    raise ValueError(
                        f"var_header_rows contains {row}, exceeding header rows {header.rows}"
                    )
        if isinstance(self.sheet, bool) or not isinstance(self.sheet, (int, str)):
            raise ValueError(f"sheet must be a 1-based index or sheet name, got {self.sheet!r}")
        if isinstance(self.sheet, int) and self.sheet < 1:
            raise ValueError("sheet index must be a 1-based positive integer")
        if isinstance(self.sheet, str) and not self.sheet.strip():
            raise ValueError("sheet name must not be empty")


def apply_wide_override(config: WideExcelConfig, override: ConfigOverride) -> WideExcelConfig:
    """Apply a :class:`WideConfigOverride` to produce a new config instance."""
    if not isinstance(override, WideConfigOverride):
        raise ValueError(
            f"apply_wide_override requires WideConfigOverride, got {type(override).__name__}"
        )

    header_config = config.excel_config.header_config
    header_changed = (
        (override.header_rows is not None and override.header_rows != header_config.rows)
        or (override.header_row is not None and override.header_row != header_config.row)
        or (override.block is not None and override.block != header_config.block)
    )
    col_changed = any(
        value is not None
        for value in (
            override.col_filter_before,
            override.col_filter_after,
            override.col_filter_blocks,
        )
    )
    row_changed = any(
        value is not None
        for value in (
            override.row_filter_before,
            override.row_filter_after,
            override.row_filter_blocks,
        )
    )
    rename: dict[str, str] = {}
    new_id_map: dict[str, str] | None = None
    if override.id_rename is not None:
        rename = dict(override.id_rename)
        new_id_map = rename_mapping(config.id_map, rename, what="id_map")
    id_changed = new_id_map is not None and new_id_map != config.id_map
    if not any(
        (
            header_changed,
            col_changed,
            row_changed,
            id_changed,
            override.var_pattern is not None,
            override.var_header_rows is not None,
            override.read_hidden is not None,
        )
    ):
        raise ValueError("WideConfigOverride must change at least one effective field")

    kw: dict[str, Any] = {}
    if override.var_pattern is not None:
        kw["var_pattern"] = override.var_pattern
    if override.var_header_rows is not None:
        kw["var_header_rows"] = override.var_header_rows
    if override.read_hidden is not None:
        kw["read_hidden"] = override.read_hidden
    if id_changed and new_id_map is not None:
        kw["id_map"] = new_id_map
        if config.primary_id and config.primary_id in rename:
            kw["primary_id"] = rename[config.primary_id]

    excel_kw: dict[str, Any] = {}
    if header_changed:
        hc_kw: dict[str, Any] = {
            "rows": override.header_rows
            if override.header_rows is not None
            else header_config.rows,
            "row": override.header_row
            if override.header_row is not None
            else header_config.row,
        }
        if override.block is not None:
            hc_kw["block"] = override.block
        elif header_config.block is not None:
            hc_kw["block"] = header_config.block
        excel_kw["header_config"] = HeaderConfig(**hc_kw)
    if col_changed:
        excel_kw["col_filter"] = _rebuild_filter(
            config.excel_config.col_filter,
            before=override.col_filter_before,
            after=override.col_filter_after,
            blocks=override.col_filter_blocks,
        )
    if row_changed:
        excel_kw["row_filter"] = _rebuild_filter(
            config.excel_config.row_filter,
            before=override.row_filter_before,
            after=override.row_filter_after,
            blocks=override.row_filter_blocks,
        )
    if excel_kw:
        new_excel = config.excel_config.model_copy(update=excel_kw)
        return replace(config, excel_config=new_excel, **kw)
    return replace(config, **kw)


def build_clean_matrix(raw: bytes, *, config: WideExcelConfig) -> np.ndarray:
    """Read the sheet, apply filters, drop hidden rows/columns, and return the matrix."""
    try:
        xl = PyXL(file=io.BytesIO(raw), sheet=config.sheet)
    except Exception as exc:
        raise WorkbookReadError(f"Failed to read workbook (sheet={config.sheet!r}): {exc}") from exc
    pe = PyExcel(xl, config.read_hidden, config.excel_config)
    return pe.matrix


def _var_value_from_rows(
    matrix: np.ndarray,
    column_pos: int,
    rows: list[int],
    fallback: str,
) -> str:
    parts = [header_text(matrix[row - 1, column_pos]) for row in rows]
    parts = [part for part in parts if part]
    return "/".join(parts) if parts else fallback


def _try_python_path(
    matrix: np.ndarray,
    config: WideExcelConfig,
) -> tuple[list[dict], int]:
    n_rows, n_cols = matrix.shape
    if n_rows == 0 or n_cols == 0:
        raise ExtractionFailure("Filtered matrix is empty (0 rows or 0 columns)")

    header_config = config.excel_config.header_config
    header_row = header_config.row
    if (
        header_config.block
        and header_config.row == 1
        and any(value > 1 for value in header_config.block.values())
    ):
        header_row = max(header_config.block.values())

    if header_row > n_rows:
        raise ExtractionFailure(
            f"Configured header_row={header_config.row} exceeds clean matrix row count {n_rows}"
        )

    if header_config.block:
        names, block_rows = zip(*header_config.block.items(), strict=True)
        level_idx = {name: i for i, name in enumerate(names)}
        df = pd.DataFrame(matrix[header_config.rows :])
        df.columns = pd.MultiIndex.from_arrays(
            matrix[[i - 1 for i in block_rows]],
            names=names,
        )
        df.columns = df.columns.map(lambda x: tuple(map(str, x)))

        id_col_set = set(config.id_map)
        id_col_pos_for: dict[str, int] = {}
        for pos, col in enumerate(df.columns):
            if col[-1] in id_col_set and col[-1] not in id_col_pos_for:
                id_col_pos_for[col[-1]] = pos

        missing = [
            key
            for key in config.id_map
            if key not in id_col_pos_for and key not in level_idx
        ]
        if missing:
            raise ExtractionFailure(
                f"Header row {header_row} is missing configured id columns: {missing}",
                ctx={
                    "actual_columns": sorted({col[-1] for col in df.columns}),
                    "block_levels": list(level_idx),
                    "missing": missing,
                },
            )
        if config.primary_id in level_idx:
            raise ExtractionFailure(
                f"primary_id={config.primary_id!r} cannot come from a block dimension; use an inline id column"
            )

        primary_pos = id_col_pos_for[config.primary_id]
        mask = df.iloc[:, primary_pos].apply(lambda value: not is_nullish(value))
        df = df[mask.to_numpy()].reset_index(drop=True)

        dynamic_cols: list[tuple[int, tuple[str, ...], str]] = []
        var_re = config._var_re
        for pos, col in enumerate(df.columns):
            if col[-1] in id_col_set:
                continue
            if not var_re.search(col[-1]):
                continue
            var_value = (
                _var_value_from_rows(matrix, pos, config.var_header_rows, col[-1])
                if config.var_header_rows
                else col[-1]
            )
            dynamic_cols.append((pos, col, var_value))

        if not dynamic_cols:
            raise ExtractionFailure(
                f"Header row {header_row} has no header matching var_pattern={config.var_pattern!r}",
                ctx={"candidate_columns": sorted({col[-1] for col in df.columns})},
            )

        rows_by_id: dict[tuple, dict] = {}
        for _, row in df.iterrows():
            for col_pos, col, var_value in dynamic_cols:
                qty = to_number(row.iloc[col_pos])
                if qty is None:
                    continue
                id_vals: dict[str, object] = {}
                for excel_key, json_key in config.id_map.items():
                    if excel_key in level_idx:
                        id_vals[json_key] = to_id_value(col[level_idx[excel_key]])
                    else:
                        id_vals[json_key] = to_id_value(row.iloc[id_col_pos_for[excel_key]])

                row_key = tuple(id_vals[k] for k in config.id_map.values())
                if row_key not in rows_by_id:
                    rows_by_id[row_key] = {**id_vals, "data": []}
                rows_by_id[row_key]["data"].append(
                    {config.var_name: var_value, config.value_name: qty}
                )

        rows = list(rows_by_id.values())
    else:
        raw_header = [header_text(value) for value in matrix[header_row - 1]]
        df = pd.DataFrame(matrix[header_config.rows :], columns=raw_header)

        id_positions: dict[str, int] = {}
        for pos, raw_name in enumerate(raw_header):
            if raw_name is not None and raw_name not in id_positions:
                id_positions[raw_name] = pos

        missing = [key for key in config.id_map if key not in id_positions]
        if missing:
            raise ExtractionFailure(
                f"Header row {header_row} is missing configured id columns: {missing}",
                ctx={
                    "actual_columns": [h for h in raw_header if h],
                    "missing": missing,
                },
            )

        primary_pos = id_positions[config.primary_id]
        mask = df.iloc[:, primary_pos].apply(lambda value: not is_nullish(value))
        df = df[mask.to_numpy()].reset_index(drop=True)

        var_header_rows = config.var_header_rows or [header_row]
        for row_number in var_header_rows:
            if row_number > n_rows:
                raise ExtractionFailure(
                    f"var_header_rows contains {row_number}, exceeding clean matrix row count {n_rows}"
                )

        id_col_set = set(config.id_map)
        var_re = config._var_re
        dynamic_cols: list[tuple[int, str]] = []
        for i, col_name in enumerate(raw_header):
            if col_name in id_col_set or col_name is None:
                continue
            if not var_re.search(col_name):
                continue
            var_value = _var_value_from_rows(matrix, i, var_header_rows, col_name)
            dynamic_cols.append((i, var_value))

        if not dynamic_cols:
            raise ExtractionFailure(
                f"Header row {header_row} has no header matching var_pattern={config.var_pattern!r}",
                ctx={"candidate_columns": [h for h in raw_header if h]},
            )

        id_sources = [
            (id_positions[raw_name], json_name)
            for raw_name, json_name in config.id_map.items()
        ]
        rows: list[dict] = []
        for _, row in df.iterrows():
            id_vals = {
                json_name: to_id_value(row.iloc[pos])
                for pos, json_name in id_sources
            }
            data = []
            for pos, var_value in dynamic_cols:
                qty = to_number(row.iloc[pos])
                if qty is None:
                    continue
                data.append({config.var_name: var_value, config.value_name: qty})
            if not data:
                continue
            rows.append({**id_vals, "data": data})

    if not rows:
        raise ExtractionFailure(
            "Unpivot produced 0 rows (ids and dynamic columns exist, but all qty cells are null/non-numeric)"
        )

    return rows, len(dynamic_cols)


def try_extract_wide(raw: bytes, config: WideExcelConfig) -> tuple[list[dict], int]:
    """Extract wide rows deterministically, returning ``(rows, dynamic_column_count)``."""
    matrix = build_clean_matrix(raw, config=config)
    return _try_python_path(matrix, config)


def extract_wide(raw: bytes, config: WideExcelConfig) -> ExtractionResult:
    """Run deterministic wide-table extraction and return rows plus diagnostics."""
    rows, dynamic_count = try_extract_wide(raw, config)
    return ExtractionResult(
        rows=rows,
        via="python",
        meta={"dynamic_columns": dynamic_count},
    )
