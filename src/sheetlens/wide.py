"""Deterministic wide-table (unpivot) extraction.

A wide workbook has one row per business identifier and dynamic date columns.
The engine filters rows/columns, removes hidden rows/columns by default, and
unpivots dynamic columns into a ``data`` list.
"""

from __future__ import annotations

import io
import re
from collections import Counter
from dataclasses import dataclass, field, replace
from typing import Annotated, Any

import numpy as np
from pydantic import Field, field_validator

from ._mapping import rename_mapping, validate_mapping
from .cells import _py_scalar, header_text, is_nullish, to_id_value, to_json_value, to_number
from .core import ExcelConfig, FilterBlock, FilterConfig, HeaderConfig, PyExcel, PyXL
from .dates import parse_cell_date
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

    header_row: _PositiveInt | None = Field(None, description="1-based header row inside the clean matrix")
    header_rows: _PositiveInt | None = Field(None, description="Total header row count (overrides header_config.rows)")
    block: dict[str, _PositiveInt] | None = Field(
        None,
        description="Multi-level header: dimension name -> 1-based clean-matrix row",
    )
    var_pattern: str | None = Field(None, min_length=1, description="Regex matching dynamic column headers")
    var_header_rows: list[_PositiveInt] | None = Field(
        None, description="1-based clean-matrix rows concatenated to form var_value"
    )
    read_hidden: bool | None = Field(None, strict=True, description="Whether hidden rows/columns are read")
    id_rename: dict[str, str] | None = Field(None, description="Mapping {expected id column: actual id column}")
    col_filter_before: _NonNegativeInt | None = Field(None, description="Override col_filter.before")
    col_filter_after: _NonNegativeInt | None = Field(None, description="Override col_filter.after")
    col_filter_blocks: list[FilterBlock] | None = Field(None, description="Override col_filter.blocks")
    row_filter_before: _NonNegativeInt | None = Field(None, description="Override row_filter.before")
    row_filter_after: _NonNegativeInt | None = Field(None, description="Override row_filter.after")
    row_filter_blocks: list[FilterBlock] | None = Field(None, description="Override row_filter.blocks")

    @field_validator("block")
    @classmethod
    def _validate_block(cls, value: dict[str, int] | None) -> dict[str, int] | None:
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
    fields_set: set[str],
    prefix: str,
) -> FilterConfig:
    kw: dict[str, Any] = {"axis": cf.axis, "mode": cf.mode}
    eff_before = before if f"{prefix}_before" in fields_set else cf.before
    eff_after = after if f"{prefix}_after" in fields_set else cf.after
    eff_blocks = blocks if f"{prefix}_blocks" in fields_set else cf.blocks
    if eff_before is not None:
        kw["before"] = eff_before
    if eff_after is not None:
        kw["after"] = eff_after
    if cf.positions is not None:
        kw["positions"] = cf.positions
    if eff_blocks is not None:
        kw["blocks"] = [
            block if isinstance(block, FilterBlock) else FilterBlock.model_validate(block) for block in eff_blocks
        ]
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
            raise ValueError(f"primary_id={self.primary_id!r} must be a key of id_map; keys={list(self.id_map)}")
        try:
            self._var_re = re.compile(self.var_pattern)
        except re.error as exc:
            raise ValueError(f"var_pattern is not a valid regex: {self.var_pattern!r} ({exc})") from exc
        header = self.excel_config.header_config
        if header.row > header.rows:
            raise ValueError(f"header_config.row={header.row} must not exceed header_config.rows={header.rows}")
        if header.block:
            invalid_block = {name: row for name, row in header.block.items() if row < 1 or row > header.rows}
            if invalid_block:
                raise ValueError(f"header_config.block rows must be within 1..{header.rows}: {invalid_block}")
            if self.primary_id in header.block:
                raise ValueError(
                    f"primary_id={self.primary_id!r} cannot come from a block dimension; use an inline id column"
                )
        if self.var_header_rows is not None:
            if not self.var_header_rows:
                raise ValueError("var_header_rows must be None (default) or a non-empty list")
            for row in self.var_header_rows:
                if isinstance(row, bool) or not isinstance(row, int) or row < 1:
                    raise ValueError(f"var_header_rows elements must be >=1 ints, got {self.var_header_rows!r}")
                if row > header.rows:
                    raise ValueError(f"var_header_rows contains {row}, exceeding header rows {header.rows}")
        if isinstance(self.sheet, bool) or not isinstance(self.sheet, (int, str)):
            raise ValueError(f"sheet must be a 1-based index or sheet name, got {self.sheet!r}")
        if isinstance(self.sheet, int) and self.sheet < 1:
            raise ValueError("sheet index must be a 1-based positive integer")
        if isinstance(self.sheet, str) and not self.sheet.strip():
            raise ValueError("sheet name must not be empty")


def apply_wide_override(config: WideExcelConfig, override: ConfigOverride) -> WideExcelConfig:
    """Apply a :class:`WideConfigOverride` to produce a new config instance."""
    if not isinstance(override, WideConfigOverride):
        raise ValueError(f"apply_wide_override requires WideConfigOverride, got {type(override).__name__}")

    fields_set = override.model_fields_set
    header_config = config.excel_config.header_config
    header_changed = (
        (override.header_rows is not None and override.header_rows != header_config.rows)
        or (override.header_row is not None and override.header_row != header_config.row)
        or ("block" in fields_set and override.block != header_config.block)
    )
    new_col_filter = _rebuild_filter(
        config.excel_config.col_filter,
        before=override.col_filter_before,
        after=override.col_filter_after,
        blocks=override.col_filter_blocks,
        fields_set=fields_set,
        prefix="col_filter",
    )
    col_changed = new_col_filter != config.excel_config.col_filter

    new_row_filter = _rebuild_filter(
        config.excel_config.row_filter,
        before=override.row_filter_before,
        after=override.row_filter_after,
        blocks=override.row_filter_blocks,
        fields_set=fields_set,
        prefix="row_filter",
    )
    row_changed = new_row_filter != config.excel_config.row_filter

    rename: dict[str, str] = {}
    new_id_map: dict[str, str] | None = None
    if override.id_rename is not None:
        rename = dict(override.id_rename)
        new_id_map = rename_mapping(config.id_map, rename, what="id_map")
    id_changed = new_id_map is not None and new_id_map != config.id_map
    var_pattern_changed = override.var_pattern is not None and override.var_pattern != config.var_pattern
    var_header_rows_changed = "var_header_rows" in fields_set and override.var_header_rows != config.var_header_rows
    read_hidden_changed = override.read_hidden is not None and override.read_hidden != config.read_hidden
    if not any(
        (
            header_changed,
            col_changed,
            row_changed,
            id_changed,
            var_pattern_changed,
            var_header_rows_changed,
            read_hidden_changed,
        )
    ):
        raise ValueError("WideConfigOverride must change at least one effective field")

    kw: dict[str, Any] = {}
    if var_pattern_changed:
        kw["var_pattern"] = override.var_pattern
    if var_header_rows_changed:
        kw["var_header_rows"] = override.var_header_rows
    if read_hidden_changed:
        kw["read_hidden"] = override.read_hidden
    if id_changed and new_id_map is not None:
        kw["id_map"] = new_id_map
        if config.primary_id and config.primary_id in rename:
            kw["primary_id"] = rename[config.primary_id]

    excel_kw: dict[str, Any] = {}
    if header_changed:
        hc_kw: dict[str, Any] = {
            "rows": override.header_rows if override.header_rows is not None else header_config.rows,
            "row": override.header_row if override.header_row is not None else header_config.row,
        }
        if "block" in fields_set:
            if override.block is not None:
                hc_kw["block"] = override.block
        elif header_config.block is not None:
            hc_kw["block"] = header_config.block
        excel_kw["header_config"] = HeaderConfig(**hc_kw)
    if col_changed:
        excel_kw["col_filter"] = new_col_filter
    if row_changed:
        excel_kw["row_filter"] = new_row_filter
    if excel_kw:
        new_excel = config.excel_config.model_copy(update=excel_kw)
        return replace(config, excel_config=new_excel, **kw)
    return replace(config, **kw)


def build_clean_matrix(
    raw: bytes,
    *,
    config: WideExcelConfig,
    xl: PyXL | None = None,
) -> np.ndarray:
    """Read the sheet, apply filters, drop hidden rows/columns, and return the matrix.

    Pass a preloaded ``xl`` (:class:`PyXL`) to reuse an already parsed worksheet
    across multiple candidate configs on the same sheet. Raises :class:`ValueError`
    if ``xl`` was opened on a different sheet than ``config.sheet``.
    """
    owns_xl = xl is None
    if xl is None:
        try:
            xl = PyXL(file=io.BytesIO(raw), sheet=config.sheet)
        except Exception as exc:
            raise WorkbookReadError(f"Failed to read workbook (sheet={config.sheet!r}): {exc}") from exc
    else:
        if isinstance(config.sheet, str):
            if xl.ws.title != config.sheet:
                raise ValueError(f"Preloaded PyXL sheet {xl.ws.title!r} does not match config.sheet={config.sheet!r}")
        else:
            sheets = xl.wb.worksheets
            if not (1 <= config.sheet <= len(sheets) and sheets[config.sheet - 1] is xl.ws):
                raise ValueError(
                    f"Preloaded PyXL sheet {xl.ws.title!r} does not match 1-based config.sheet={config.sheet}"
                )
    try:
        pe = PyExcel(xl, config.read_hidden, config.excel_config)
        try:
            return pe.matrix
        except ValueError as exc:
            raise ExtractionFailure(
                f"Filter configuration out of bounds: {exc}",
                ctx={"sheet": config.sheet},
            ) from exc
    finally:
        if owns_xl:
            xl.close()


def _wide_header_text(
    value: object,
    *,
    id_cols: set[str] | None = None,
) -> tuple[str | None, bool]:
    """Normalize a wide-table header cell, converting Excel serial dates to ISO."""
    text = header_text(value)
    if text is None:
        return None, False
    if id_cols is not None and text in id_cols:
        return text, False
    scalar = _py_scalar(value)
    if isinstance(scalar, (int, float)) and not isinstance(scalar, bool):
        parsed = parse_cell_date(scalar)
        if parsed.date is not None:
            return parsed.date.isoformat(), True
    return text, False


def _var_value_from_rows(
    matrix: np.ndarray,
    column_pos: int,
    rows: list[int],
    fallback: str,
) -> tuple[str, bool]:
    parts: list[str] = []
    used_serial = False
    for row in rows:
        part, is_serial = _wide_header_text(matrix[row - 1, column_pos])
        if part:
            parts.append(part)
            used_serial = used_serial or is_serial
    return ("/".join(parts) if parts else fallback), used_serial


def _duplicate_id_failure(
    config: WideExcelConfig,
    id_vals: dict[str, object],
    first_row: int,
    duplicate_row: int,
) -> ExtractionFailure:
    duplicate = {key: to_json_value(id_vals[key]) for key in config.id_map.values()}
    label = ", ".join(f"{key}={duplicate[key]!r}" for key in config.id_map.values())
    return ExtractionFailure(
        f"Duplicate id values in wide table (rows {first_row} and {duplicate_row}): {label}",
        ctx={
            "id_fields": list(config.id_map.values()),
            "duplicate_id": duplicate,
            "first_row": first_row,
            "duplicate_row": duplicate_row,
        },
        repairable=False,
    )


@dataclass(frozen=True)
class _ResolvedWideHeader:
    inline_id_sources: list[tuple[int, str]]
    primary_pos: int
    dynamic_cols: list[tuple[int, str, dict[str, object]]]
    block_levels: list[str]
    has_block_id_bindings: bool = False
    serial_headers: int = 0


@dataclass(frozen=True)
class _WideExtractionStats:
    rows: list[dict]
    dynamic_columns: int
    skipped_cells: int = 0
    skipped_samples: list[dict[str, object]] = field(default_factory=list)
    serial_headers: int = 0


def _resolve_wide_header(
    matrix: np.ndarray,
    config: WideExcelConfig,
    header_row: int,
) -> _ResolvedWideHeader:
    n_rows, _ = matrix.shape
    header_config = config.excel_config.header_config
    normalized_id_map = {k.strip(): v for k, v in config.id_map.items()}
    raw_by_stripped = {k.strip(): k for k in config.id_map}
    primary_stripped = (config.primary_id or "").strip()
    id_col_set = set(normalized_id_map)

    block_cols: list[tuple[str, ...]] | None = None
    level_idx: dict[str, int] = {}
    leaf_serial_flags: list[bool] = []
    if header_config.block:
        names, block_rows = zip(*header_config.block.items(), strict=True)
        for br in block_rows:
            if br > n_rows:
                raise ExtractionFailure(f"Configured block row {br} exceeds clean matrix row count {n_rows}")
        level_idx = {name.strip(): i for i, name in enumerate(names)}
        arrays: list[list[str]] = []
        last_idx = len(block_rows) - 1
        for idx, br in enumerate(block_rows):
            if idx == last_idx:
                row_vals: list[str] = []
                for v in matrix[br - 1]:
                    text, is_serial = _wide_header_text(v, id_cols=id_col_set)
                    row_vals.append(text or "")
                    leaf_serial_flags.append(is_serial)
                arrays.append(row_vals)
            else:
                arrays.append([header_text(v) or "" for v in matrix[br - 1]])
        block_cols = list(zip(*arrays, strict=True))
        leaf_headers: list[str | None] = [col[-1] or None for col in block_cols]
    else:
        leaf_headers = []
        for value in matrix[header_row - 1]:
            text, is_serial = _wide_header_text(value, id_cols=id_col_set)
            leaf_headers.append(text)
            leaf_serial_flags.append(is_serial)

    inline_id_keys = [key for key in normalized_id_map if key not in level_idx]
    leaf_counts = Counter(h for h in leaf_headers if h is not None)
    duplicate_ids = [raw_by_stripped[key] for key in inline_id_keys if leaf_counts.get(key, 0) > 1]
    if duplicate_ids:
        hint = (
            " (inline id columns must appear once on the sheet, not repeated inside each block group)"
            if level_idx
            else ""
        )
        raise ExtractionFailure(
            f"Header row {header_row} contains duplicate configured id columns: {duplicate_ids}{hint}",
            ctx={
                "duplicate_columns": duplicate_ids,
                "actual_columns": [h for h in leaf_headers if h],
            },
        )

    id_positions: dict[str, int] = {}
    for pos, name in enumerate(leaf_headers):
        if name is not None and name not in id_positions:
            id_positions[name] = pos

    missing = [raw_by_stripped[key] for key in inline_id_keys if key not in id_positions]
    if missing:
        ctx: dict[str, object] = {
            "actual_columns": (sorted({h for h in leaf_headers if h}) if level_idx else [h for h in leaf_headers if h]),
            "missing": missing,
        }
        if level_idx:
            ctx["block_levels"] = list(level_idx)
        raise ExtractionFailure(
            f"Header row {header_row} is missing configured id columns: {missing}",
            ctx=ctx,
        )
    if primary_stripped in level_idx:
        raise ExtractionFailure(
            f"primary_id={config.primary_id!r} cannot come from a block dimension; use an inline id column"
        )

    var_header_rows = config.var_header_rows or ([] if level_idx else [header_row])
    for row_number in var_header_rows:
        if row_number > n_rows:
            raise ExtractionFailure(f"var_header_rows contains {row_number}, exceeding clean matrix row count {n_rows}")

    var_re = config._var_re
    block_id_bindings = [
        (level_idx[stripped_key], json_key)
        for stripped_key, json_key in normalized_id_map.items()
        if stripped_key in level_idx
    ]
    dynamic_cols: list[tuple[int, str, dict[str, object]]] = []
    serial_headers = 0
    for pos, col_name in enumerate(leaf_headers):
        if col_name is None or col_name in id_col_set:
            continue
        if not var_re.search(col_name):
            continue
        if var_header_rows:
            var_value, rows_serial = _var_value_from_rows(matrix, pos, var_header_rows, col_name)
            is_serial = rows_serial or leaf_serial_flags[pos]
        else:
            var_value = col_name
            is_serial = leaf_serial_flags[pos]
        if is_serial:
            serial_headers += 1
        block_vals = (
            {json_key: to_id_value(block_cols[pos][lvl]) for lvl, json_key in block_id_bindings}
            if block_cols is not None and block_id_bindings
            else {}
        )
        dynamic_cols.append((pos, var_value, block_vals))

    if not dynamic_cols:
        candidates = sorted({h for h in leaf_headers if h}) if level_idx else [h for h in leaf_headers if h]
        raise ExtractionFailure(
            f"Header row {header_row} has no header matching var_pattern={config.var_pattern!r}",
            ctx={"candidate_columns": candidates},
        )

    if not level_idx:
        var_counts = Counter(var_value for _, var_value, _ in dynamic_cols)
        duplicate_vars = [v for v, count in var_counts.items() if count > 1]
        if duplicate_vars:
            raise ExtractionFailure(
                f"Header row {header_row} contains duplicate dynamic headers: {duplicate_vars}",
                ctx={
                    "duplicate_dynamic_headers": duplicate_vars,
                    "dynamic_headers": [var_value for _, var_value, _ in dynamic_cols],
                },
            )

    inline_id_sources = [
        (id_positions[stripped_key], normalized_id_map[stripped_key]) for stripped_key in inline_id_keys
    ]
    return _ResolvedWideHeader(
        inline_id_sources=inline_id_sources,
        primary_pos=id_positions[primary_stripped],
        dynamic_cols=dynamic_cols,
        block_levels=list(level_idx),
        has_block_id_bindings=bool(block_id_bindings),
        serial_headers=serial_headers,
    )


def _extract_wide_stats_from_matrix(
    matrix: np.ndarray,
    config: WideExcelConfig,
) -> _WideExtractionStats:
    """Extract wide rows and cell-level diagnostics from a clean matrix."""
    n_rows, n_cols = matrix.shape
    if n_rows == 0 or n_cols == 0:
        raise ExtractionFailure("Filtered matrix is empty (0 rows or 0 columns)")

    header_config = config.excel_config.header_config
    header_row = header_config.row
    if header_config.block and header_config.row == 1 and any(value > 1 for value in header_config.block.values()):
        header_row = max(header_config.block.values())

    if header_row > n_rows:
        raise ExtractionFailure(f"Configured header_row={header_config.row} exceeds clean matrix row count {n_rows}")

    resolved = _resolve_wide_header(matrix, config, header_row)
    id_fields = list(config.id_map.values())
    rows_by_id: dict[tuple, dict] = {}
    first_source_row: dict[tuple, int] = {}
    seen_vars_by_id: dict[tuple, set[str]] = {}
    skipped_cells = 0
    skipped_samples: list[dict[str, object]] = []

    for row_offset, row in enumerate(matrix[header_config.rows :]):
        if is_nullish(row[resolved.primary_pos]):
            continue
        source_row = header_config.rows + row_offset + 1
        inline_vals = {json_key: to_id_value(row[pos]) for pos, json_key in resolved.inline_id_sources}
        if not resolved.has_block_id_bindings:
            flat_key = tuple(to_json_value(inline_vals[key]) for key in id_fields)
            prev_row = first_source_row.get(flat_key)
            if prev_row is not None and prev_row != source_row:
                raise _duplicate_id_failure(config, inline_vals, prev_row, source_row)
            first_source_row[flat_key] = source_row
        for col_pos, var_value, block_vals in resolved.dynamic_cols:
            id_vals = {**inline_vals, **block_vals} if block_vals else inline_vals
            row_key = tuple(to_json_value(id_vals[key]) for key in id_fields)
            prev_row = first_source_row.get(row_key)
            if prev_row is not None and prev_row != source_row:
                raise _duplicate_id_failure(config, id_vals, prev_row, source_row)
            first_source_row[row_key] = source_row
            raw_val = row[col_pos]
            qty = to_number(raw_val)
            if qty is None:
                if not is_nullish(raw_val):
                    skipped_cells += 1
                    if len(skipped_samples) < 5:
                        skipped_samples.append(
                            {
                                "row": source_row,
                                "column": var_value,
                                "value": to_json_value(raw_val),
                            }
                        )
                continue
            row_entry = rows_by_id.get(row_key)
            if row_entry is None:
                row_entry = {**id_vals, "data": []}
                rows_by_id[row_key] = row_entry
                seen_vars_by_id[row_key] = {var_value}
            else:
                seen_vars = seen_vars_by_id[row_key]
                if var_value in seen_vars:
                    duplicate = {key: to_json_value(id_vals[key]) for key in id_fields}
                    raise ExtractionFailure(
                        f"Duplicate dynamic header {var_value!r} for the same id on row {source_row}; "
                        "bind the block dimension in id_map or include it in var_header_rows",
                        ctx={
                            "id_values": duplicate,
                            "duplicate_var": var_value,
                            "row": source_row,
                            "block_levels": resolved.block_levels,
                        },
                    )
                seen_vars.add(var_value)
            row_entry["data"].append({config.var_name: var_value, config.value_name: qty})

    rows = list(rows_by_id.values())
    if not rows:
        ctx: dict[str, object] = {}
        if skipped_cells:
            ctx["skipped_cells"] = skipped_cells
            ctx["skipped_samples"] = skipped_samples
        raise ExtractionFailure(
            "Unpivot produced 0 rows (ids and dynamic columns exist, but all qty cells are null/non-numeric)",
            ctx=ctx or None,
        )

    normalized_rows = [{str(k): to_json_value(v) for k, v in row.items()} for row in rows]
    return _WideExtractionStats(
        rows=normalized_rows,
        dynamic_columns=len(resolved.dynamic_cols),
        skipped_cells=skipped_cells,
        skipped_samples=skipped_samples,
        serial_headers=resolved.serial_headers,
    )


def try_extract_wide_from_matrix(
    matrix: np.ndarray,
    config: WideExcelConfig,
) -> tuple[list[dict], int]:
    """Extract wide rows from an already-built clean matrix.

    Returns ``(rows, dynamic_column_count)`` or raises ``ExtractionFailure``.
    """
    stats = _extract_wide_stats_from_matrix(matrix, config)
    return stats.rows, stats.dynamic_columns


def try_extract_wide(raw: bytes, config: WideExcelConfig) -> tuple[list[dict], int]:
    """Extract wide rows deterministically, returning ``(rows, dynamic_column_count)``."""
    matrix = build_clean_matrix(raw, config=config)
    return try_extract_wide_from_matrix(matrix, config)


def extract_wide(raw: bytes, config: WideExcelConfig) -> ExtractionResult:
    """Run deterministic wide-table extraction and return rows plus diagnostics."""
    matrix = build_clean_matrix(raw, config=config)
    stats = _extract_wide_stats_from_matrix(matrix, config)
    meta: dict[str, Any] = {"dynamic_columns": stats.dynamic_columns}
    if stats.skipped_cells:
        meta["skipped_cells"] = stats.skipped_cells
        meta["skipped_samples"] = stats.skipped_samples
    return ExtractionResult(
        rows=stats.rows,
        via="python",
        meta=meta,
    )
