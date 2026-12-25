"""Deterministic long-table extraction.

A long table has one record per row. The caller supplies a column map, the
date column name, and the target date format. Extraction uses rule-based
parsing only.
"""

from __future__ import annotations

import io
import re
from collections import Counter
from collections.abc import Callable
from dataclasses import dataclass, field, replace
from typing import Annotated, Any

import pandas as pd
from openpyxl import load_workbook
from pydantic import Field

from ._mapping import rename_mapping, validate_mapping
from .cells import EXCEL_ERRORS, clean_cell, header_text, to_json_value
from .dates import NormalizeReport, excel_serial_window, normalize_column, validate_date_format
from .errors import ExtractionFailure, WorkbookReadError
from .models import ExtractionResult
from .overrides import ConfigOverride


class LongConfigOverride(ConfigOverride):
    """Structural delta for a long-table config: header row and/or column renames."""

    header_row: Annotated[int, Field(strict=True, ge=1)] | None = Field(
        None,
        description="1-based row containing the real header (overrides config.header_row)",
    )
    column_rename: dict[str, str] | None = Field(
        None,
        description="Mapping {expected column name: actual column name} for renamed columns",
    )


@dataclass
class LongExcelConfig:
    """Complete config for extracting one long-table sheet.

    Args:
        column_map: {Excel column name -> JSON output field name}. Columns are
            matched by exact name on the header row.
        date_column: One of ``column_map``'s keys, pointing to the date column.
        target_date_format: Output strftime format, e.g. ``"%Y-%m-%d"``.
        label: Diagnostic label for the config/source.
        repair_prompt: Optional extra instruction carried by the caller.
        pd_kwargs: Extra arguments forwarded to ``pandas.read_excel`` using
            0-based pandas coordinates (``sheet_name`` defaults to 0, ``header``
            defaults to 0). ``usecols`` is derived from ``column_map`` and must
            not be supplied.
    """

    column_map: dict[str, str]
    date_column: str
    target_date_format: str
    label: str = "default"
    repair_prompt: str = ""
    pd_kwargs: dict[str, Any] = field(default_factory=dict)

    def __post_init__(self) -> None:
        self.pd_kwargs = dict(self.pd_kwargs)
        if not self.label.strip():
            raise ValueError("label must not be empty")
        validate_mapping(self.column_map, what="column_map")
        try:
            validate_date_format(self.target_date_format)
        except ValueError as exc:
            raise ValueError(f"target_date_format: {exc}") from exc
        if self.date_column not in self.column_map:
            raise ValueError(f"date_column={self.date_column!r} must be a key of column_map")
        if "usecols" in self.pd_kwargs:
            raise ValueError("pd_kwargs must not contain usecols (derived from column_map keys)")
        header = self.pd_kwargs.get("header")
        if "header" in self.pd_kwargs and (isinstance(header, bool) or not isinstance(header, int) or header < 0):
            raise ValueError(f"pd_kwargs['header'] must be a pandas 0-based header row (int >= 0), got {header!r}")
        sheet_name = self.pd_kwargs.get("sheet_name")
        if "sheet_name" in self.pd_kwargs:
            valid_sheet_name = (
                isinstance(sheet_name, int) and not isinstance(sheet_name, bool) and sheet_name >= 0
            ) or (isinstance(sheet_name, str) and bool(sheet_name.strip()))
            if not valid_sheet_name:
                raise ValueError(
                    f"pd_kwargs['sheet_name'] must be a 0-based int or a non-empty sheet name, got {sheet_name!r}"
                )
        if "names" in self.pd_kwargs and self.pd_kwargs["names"] is not None:
            names_val = self.pd_kwargs["names"]
            if not isinstance(names_val, (str, bytes, list, tuple)):
                try:
                    self.pd_kwargs["names"] = list(names_val)
                except TypeError:
                    pass
        values = list(self.column_map.values())
        if len(values) != len(set(values)):
            raise ValueError("column_map contains duplicate output field names")

    @property
    def header_row(self) -> int:
        """1-based row number of the header row."""
        return self.pd_kwargs.get("header", 0) + 1

    @property
    def date_field(self) -> str:
        """JSON field name corresponding to the date column."""
        return self.column_map[self.date_column]


def apply_long_override(config: LongExcelConfig, override: ConfigOverride) -> LongExcelConfig:
    """Apply a :class:`LongConfigOverride` to produce a new config instance."""
    if not isinstance(override, LongConfigOverride):
        raise ValueError(f"apply_long_override requires LongConfigOverride, got {type(override).__name__}")
    if override.header_row is None and override.column_rename is None:
        raise ValueError("LongConfigOverride must provide header_row or column_rename")

    kw: dict[str, Any] = {}
    header_changed = False
    if override.header_row is not None and override.header_row != config.header_row:
        header_changed = True
        kw["pd_kwargs"] = {**config.pd_kwargs, "header": override.header_row - 1}
    rename_changed = False
    if override.column_rename is not None:
        rename = dict(override.column_rename)
        new_map = rename_mapping(config.column_map, rename, what="column_map")
        rename_changed = new_map != config.column_map
        if rename_changed:
            kw["column_map"] = new_map
            kw["date_column"] = rename.get(config.date_column, config.date_column)
    if not (header_changed or rename_changed):
        raise ValueError("LongConfigOverride must change at least one effective field")
    return replace(config, **kw)


def _sheet_sel(config: LongExcelConfig) -> int | str:
    """Convert pandas 0-based sheet_name into PyXL's 1-based-or-name selector."""
    sheet = config.pd_kwargs.get("sheet_name", 0)
    return sheet + 1 if isinstance(sheet, int) else sheet


def _normalize_and_build_rows(
    df: pd.DataFrame,
    *,
    config: LongExcelConfig,
) -> tuple[list[dict], NormalizeReport]:
    raw_dates = [clean_cell(v) for v in df[config.date_field].tolist()]
    normalized, report = normalize_column(
        raw_dates,
        date_column=config.date_field,
        target_date_format=config.target_date_format,
    )
    df = df.copy()
    df[config.date_field] = normalized
    rows: list[dict] = [{k: to_json_value(v) for k, v in row.items()} for row in df.to_dict(orient="records")]
    return rows, report


def _clear_excel_errors(frame: pd.DataFrame) -> pd.DataFrame:
    if frame.empty:
        return frame
    cols: list[pd.Series] = []
    changed = False
    for col_idx in range(frame.shape[1]):
        series = frame.iloc[:, col_idx]
        if series.dtype == object or pd.api.types.is_string_dtype(series):
            mask = series.map(lambda v: isinstance(v, str) and v.strip() in EXCEL_ERRORS)
            if mask.any():
                series = series.mask(mask)
                changed = True
        cols.append(series)
    if not changed:
        return frame
    out = pd.concat(cols, axis=1)
    out.columns = frame.columns
    return out


_PANDAS_DEDUP_RE = re.compile(r"^(.*)\.\d+$")


def _normalized_names(config: LongExcelConfig) -> list[str] | None:
    """Return normalized header names when ``pd_kwargs['names']`` is supplied."""
    names = config.pd_kwargs.get("names")
    if names is None or isinstance(names, (str, bytes)):
        return None
    try:
        out: list[str] = []
        for n in names:
            text = header_text(n) or str(n).strip()
            if text:
                out.append(text)
        return out
    except TypeError:
        return None


def _resolve_header_row_1b(ws: Any, config: LongExcelConfig) -> int | None:
    """Resolve the 1-based worksheet row corresponding to pandas's header row."""
    header_idx = config.pd_kwargs.get("header", 0)
    skiprows = config.pd_kwargs.get("skiprows", 0)
    if isinstance(skiprows, int) and not isinstance(skiprows, bool) and skiprows >= 0:
        return skiprows + header_idx + 1
    max_row = ws.max_row if (isinstance(ws.max_row, int) and ws.max_row > 0) else 1000
    if callable(skiprows):
        seen_unskipped = 0
        for r0 in range(max_row):
            try:
                is_skipped = bool(skiprows(r0))
            except Exception:
                return None
            if not is_skipped:
                if seen_unskipped == header_idx:
                    return r0 + 1
                seen_unskipped += 1
        return None
    if isinstance(skiprows, (list, tuple, set, frozenset, range)):
        try:
            skipped = {int(x) for x in skiprows if isinstance(x, int) and not isinstance(x, bool) and x >= 0}
        except (TypeError, ValueError):
            return None
        seen_unskipped = 0
        for r0 in range(max_row):
            if r0 not in skipped:
                if seen_unskipped == header_idx:
                    return r0 + 1
                seen_unskipped += 1
        return None
    return None


def _inspect_raw_header(raw: bytes, config: LongExcelConfig) -> list[str] | None:
    """Return normalized non-empty header names on ``config.header_row``.

    Returns ``None`` only when the workbook or header cannot be inspected.
    """
    explicit_names = _normalized_names(config)
    if explicit_names is not None:
        return explicit_names
    try:
        wb = load_workbook(io.BytesIO(raw), read_only=True, data_only=True)
    except Exception:
        return None
    try:
        sheet_sel = config.pd_kwargs.get("sheet_name", 0)
        if isinstance(sheet_sel, int):
            if not 0 <= sheet_sel < len(wb.worksheets):
                return None
            ws = wb.worksheets[sheet_sel]
        else:
            if sheet_sel not in wb.sheetnames:
                return None
            ws = wb[sheet_sel]
        header_row = _resolve_header_row_1b(ws, config)
        if header_row is None:
            return None
        row = next(
            ws.iter_rows(min_row=header_row, max_row=header_row, values_only=True),
            (),
        )
        out: list[str] = []
        for value in row:
            text = header_text(value)
            if text is not None:
                out.append(text)
        return out
    except Exception:
        return None
    finally:
        wb.close()


def _missing_header_columns(raw: bytes, config: LongExcelConfig) -> list[str] | None:
    """Inspect the header row after a pandas failure and return missing columns."""
    present_list = _inspect_raw_header(raw, config)
    if present_list is None:
        return None
    present = set(present_list)
    return [column for column in config.column_map if column.strip() not in present]


def _header_matcher(expected_columns: set[str]) -> Callable[[object], bool]:
    def _match(col: object) -> bool:
        text = header_text(col)
        if text is None:
            return False
        if text in expected_columns:
            return True
        m = _PANDAS_DEDUP_RE.match(text)
        return bool(m and m.group(1).strip() in expected_columns)

    return _match


def _check_names_duplicates(config: LongExcelConfig) -> None:
    normalized_names = _normalized_names(config)
    if normalized_names is None:
        return
    counts = Counter(normalized_names)
    duplicates = [col for col in config.column_map if counts.get(col.strip(), 0) > 1]
    if duplicates:
        raise ExtractionFailure(
            f"Header row {config.header_row} contains duplicate configured columns: {duplicates}",
            ctx={
                "columns": list(config.column_map.keys()),
                "duplicate_columns": duplicates,
                "actual_columns": normalized_names,
                "header_row": config.header_row,
                "sheet_name": config.pd_kwargs.get("sheet_name", 0),
            },
        )


def try_extract_long(
    raw: bytes,
    config: LongExcelConfig,
) -> tuple[list[dict], NormalizeReport]:
    """Extract rows deterministically, or raise :class:`ExtractionFailure`.

    This is the path used by previews and by deterministic replay.
    """
    normalized_map = {k.strip(): v for k, v in config.column_map.items()}
    expected_set = set(normalized_map)
    _check_names_duplicates(config)

    try:
        df = pd.read_excel(
            io.BytesIO(raw),
            usecols=_header_matcher(expected_set),
            **config.pd_kwargs,
        )
    except Exception as exc:
        if isinstance(exc, ValueError):
            missing = _missing_header_columns(raw, config)
            if missing:
                raise ExtractionFailure(
                    f"Header row {config.header_row} is missing configured columns: {missing}",
                    ctx={
                        "columns": list(config.column_map.keys()),
                        "missing": missing,
                        "header_row": config.header_row,
                        "sheet_name": config.pd_kwargs.get("sheet_name", 0),
                    },
                ) from exc
        raise WorkbookReadError(
            f"Failed to read Excel (sheet={config.pd_kwargs.get('sheet_name', 0)!r}): {type(exc).__name__}: {exc}"
        ) from exc

    raw_cols = [header_text(col) or str(col).strip() for col in df.columns]
    dup_bases: set[str] = set()
    col_counts = Counter(raw_cols)
    raw_col_set = set(raw_cols)
    need_raw_verify: set[str] = set()
    configured_dot_cols: set[str] = set()
    for col in raw_cols:
        if col in expected_set and col_counts[col] > 1:
            dup_bases.add(col)
        m = _PANDAS_DEDUP_RE.match(col)
        if m:
            base = m.group(1).strip()
            if base in expected_set and base in raw_col_set:
                need_raw_verify.add(base)
            if col in expected_set:
                configured_dot_cols.add(col)

    present_headers: list[str] | None = None
    if need_raw_verify or configured_dot_cols:
        present_headers = _inspect_raw_header(raw, config)

    if need_raw_verify:
        if present_headers is not None:
            raw_counts = Counter(present_headers)
            for base in need_raw_verify:
                if raw_counts.get(base, 0) > 1:
                    dup_bases.add(base)
        else:
            dup_bases.update(need_raw_verify)

    if dup_bases:
        duplicates = [col for col in config.column_map if col.strip() in dup_bases]
        raise ExtractionFailure(
            f"Header row {config.header_row} contains duplicate configured columns: {duplicates}",
            ctx={
                "columns": list(config.column_map.keys()),
                "duplicate_columns": duplicates,
                "actual_columns": present_headers or raw_cols,
                "header_row": config.header_row,
                "sheet_name": config.pd_kwargs.get("sheet_name", 0),
            },
        )

    if configured_dot_cols and present_headers is not None:
        raw_header_set = set(present_headers)
        missing_literal_dots = [
            col for col in config.column_map if col.strip() in configured_dot_cols and col.strip() not in raw_header_set
        ]
        if missing_literal_dots:
            raise ExtractionFailure(
                f"Header row {config.header_row} is missing configured columns: {missing_literal_dots}",
                ctx={
                    "columns": list(config.column_map.keys()),
                    "missing": missing_literal_dots,
                    "actual_columns": present_headers,
                    "header_row": config.header_row,
                    "sheet_name": config.pd_kwargs.get("sheet_name", 0),
                },
            )

    df = _clear_excel_errors(df)
    df = df.dropna(how="all").reset_index(drop=True)
    df.columns = raw_cols
    missing_after = [col for col in config.column_map if col.strip() not in set(df.columns)]
    if missing_after and len(df.columns) > 0:
        raise ExtractionFailure(
            f"Header row {config.header_row} is missing configured columns: {missing_after}",
            ctx={
                "columns": list(config.column_map.keys()),
                "missing": missing_after,
                "header_row": config.header_row,
                "sheet_name": config.pd_kwargs.get("sheet_name", 0),
            },
        )
    if df.empty:
        if missing_after:
            present_headers = _inspect_raw_header(raw, config)
            if present_headers:
                raise ExtractionFailure(
                    f"Header row {config.header_row} is missing configured columns: {missing_after}",
                    ctx={
                        "columns": list(config.column_map.keys()),
                        "missing": missing_after,
                        "actual_columns": present_headers,
                        "header_row": config.header_row,
                        "sheet_name": config.pd_kwargs.get("sheet_name", 0),
                    },
                )
        raise ExtractionFailure(
            f"No data rows found below header row {config.header_row}",
            ctx={
                "columns": list(config.column_map.keys()),
                "header_row": config.header_row,
                "sheet_name": config.pd_kwargs.get("sheet_name", 0),
                "total_rows": 0,
            },
        )
    ordered_src = [col.strip() for col in config.column_map]
    df = df[ordered_src].rename(columns=normalized_map)
    rows, report = _normalize_and_build_rows(df, config=config)

    if report.parsed_rows == 0:
        raise ExtractionFailure(
            f"Date column {config.date_column!r} was found, but no cell could be parsed as a date",
            ctx={
                "unparseable_samples": report.unparseable_samples,
                "total_rows": report.total_rows,
                "date_column": config.date_column,
                "serial_window": excel_serial_window(),
            },
        )
    return rows, report


def extract_long(raw: bytes, config: LongExcelConfig) -> ExtractionResult:
    """Run deterministic long-table extraction and return rows plus diagnostics."""
    rows, report = try_extract_long(raw, config)
    return ExtractionResult(
        rows=rows,
        via="python",
        meta={"date_report": report.model_dump()},
    )
