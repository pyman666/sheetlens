"""Deterministic long-table extraction.

A long table has one record per row. The caller supplies a column map, the
date column name, and the target date format. Extraction is rule-based and
performs zero LLM calls.
"""

from __future__ import annotations

import io
from dataclasses import dataclass, field, replace
from typing import Annotated, Any

import pandas as pd
from pydantic import Field

from ._mapping import rename_mapping, validate_mapping
from .cells import clean_cell
from .dates import NormalizeReport, normalize_column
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
        if not self.label.strip():
            raise ValueError("label must not be empty")
        validate_mapping(self.column_map, what="column_map")
        if not self.target_date_format.strip():
            raise ValueError("target_date_format must not be empty")
        if self.date_column not in self.column_map:
            raise ValueError(f"date_column={self.date_column!r} must be a key of column_map")
        if "usecols" in self.pd_kwargs:
            raise ValueError("pd_kwargs must not contain usecols (derived from column_map keys)")
        header = self.pd_kwargs.get("header")
        if "header" in self.pd_kwargs and (
            isinstance(header, bool) or not isinstance(header, int) or header < 0
        ):
            raise ValueError(
                "pd_kwargs['header'] must be a pandas 0-based header row (int >= 0), "
                f"got {header!r}"
            )
        sheet_name = self.pd_kwargs.get("sheet_name")
        if "sheet_name" in self.pd_kwargs:
            valid_sheet_name = (
                isinstance(sheet_name, int)
                and not isinstance(sheet_name, bool)
                and sheet_name >= 0
            ) or (isinstance(sheet_name, str) and bool(sheet_name.strip()))
            if not valid_sheet_name:
                raise ValueError(
                    "pd_kwargs['sheet_name'] must be a 0-based int or a non-empty sheet name, "
                    f"got {sheet_name!r}"
                )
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
        raise ValueError(
            f"apply_long_override requires LongConfigOverride, got {type(override).__name__}"
        )
    if override.header_row is None and override.column_rename is None:
        raise ValueError("LongConfigOverride must provide header_row or column_rename")

    kw: dict[str, Any] = {}
    header_changed = (
        override.header_row is not None and override.header_row != config.header_row
    )
    if header_changed:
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
    rows: list[dict] = [
        {k: clean_cell(v) for k, v in row.items()}
        for row in df.to_dict(orient="records")
    ]
    return rows, report


def try_extract_long(
    raw: bytes,
    config: LongExcelConfig,
) -> tuple[list[dict], NormalizeReport]:
    """Extract rows deterministically, or raise :class:`ExtractionFailure`.

    This is the path used by previews and by deterministic replay.
    """
    try:
        df = pd.read_excel(
            io.BytesIO(raw),
            usecols=list(config.column_map.keys()),
            **config.pd_kwargs,
        )
    except ValueError as exc:
        message = str(exc)
        if "usecols" in message.lower():
            raise ExtractionFailure(
                message,
                ctx={
                    "columns": list(config.column_map.keys()),
                    "header_row": config.header_row,
                    "sheet_name": config.pd_kwargs.get("sheet_name", 0),
                },
            ) from exc
        raise WorkbookReadError(
            f"Failed to read Excel (sheet={config.pd_kwargs.get('sheet_name', 0)!r}): {message}"
        ) from exc
    except Exception as exc:
        raise WorkbookReadError(
            f"Failed to read Excel (sheet={config.pd_kwargs.get('sheet_name', 0)!r}): "
            f"{type(exc).__name__}: {exc}"
        ) from exc

    df = df.dropna(how="all").reset_index(drop=True)
    df = df.rename(columns=config.column_map)
    rows, report = _normalize_and_build_rows(df, config=config)

    if report.parsed_rows == 0:
        raise ExtractionFailure(
            f"Date column {config.date_column!r} was found, but no cell could be parsed as a date",
            ctx={
                "unparseable_samples": report.unparseable_samples,
                "total_rows": report.total_rows,
                "date_column": config.date_column,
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
