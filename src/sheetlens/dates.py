"""Deterministic date probing and normalization.

Dates are normalized with rules only: no LLM call is needed or desirable.
"""

from __future__ import annotations

import math
import re
from collections import Counter
from collections.abc import Iterable
from dataclasses import dataclass
from datetime import date, datetime, timedelta

from pydantic import BaseModel, Field

# Excel serial dates use an epoch of 1899-12-30 (accounting for the 1900 leap-year bug).
_EXCEL_EPOCH: date = date(1899, 12, 30)
_EXCEL_SERIAL_MIN: int = 1  # 1900-01-01
_EXCEL_SERIAL_MAX: int = 73415  # 2100-12-31

_STRING_FORMATS: list[tuple[str, re.Pattern[str]]] = [
    ("%Y-%m-%d %H:%M:%S", re.compile(r"^\d{4}-\d{1,2}-\d{1,2}[ T]\d{1,2}:\d{2}:\d{2}")),
    ("%Y/%m/%d %H:%M:%S", re.compile(r"^\d{4}/\d{1,2}/\d{1,2}[ T]\d{1,2}:\d{2}:\d{2}")),
    ("%Y-%m-%d", re.compile(r"^\d{4}-\d{1,2}-\d{1,2}$")),
    ("%Y/%m/%d", re.compile(r"^\d{4}/\d{1,2}/\d{1,2}$")),
    ("%Y.%m.%d", re.compile(r"^\d{4}\.\d{1,2}\.\d{1,2}$")),
    ("%Y%m%d", re.compile(r"^\d{8}$")),
    ("%d/%m/%Y", re.compile(r"^\d{1,2}/\d{1,2}/\d{4}$")),
    ("%m/%d/%Y", re.compile(r"^\d{1,2}/\d{1,2}/\d{4}$")),
    ("%Y年%m月%d日", re.compile(r"^\d{4}年\d{1,2}月\d{1,2}日$")),
]


@dataclass(frozen=True)
class ParsedCell:
    """Result of parsing one cell as a date."""

    date: date | None
    source_kind: str  # datetime_cell / string:<format> / excel_serial / unparseable


def parse_cell_date(value: object) -> ParsedCell:
    """Parse a single cell into a date, retaining its source-kind classification."""
    if value is None or value == "":
        return ParsedCell(None, "unparseable")

    if isinstance(value, datetime):
        return ParsedCell(value.date(), "datetime_cell")
    if isinstance(value, date):
        return ParsedCell(value, "datetime_cell")
    if isinstance(value, bool):
        return ParsedCell(None, "unparseable")

    if isinstance(value, int):
        if _EXCEL_SERIAL_MIN <= value <= _EXCEL_SERIAL_MAX:
            return ParsedCell(_EXCEL_EPOCH + timedelta(days=value), "excel_serial")
        return ParsedCell(None, "unparseable")

    if isinstance(value, float):
        if not math.isfinite(value):
            return ParsedCell(None, "unparseable")
        nv = int(value)
        if _EXCEL_SERIAL_MIN <= nv <= _EXCEL_SERIAL_MAX:
            return ParsedCell(_EXCEL_EPOCH + timedelta(days=nv), "excel_serial")
        return ParsedCell(None, "unparseable")

    if isinstance(value, str):
        text = value.strip()
        if not text:
            return ParsedCell(None, "unparseable")
        for py_fmt, rgx in _STRING_FORMATS:
            if not rgx.match(text):
                continue
            try:
                return ParsedCell(datetime.strptime(text, py_fmt).date(), f"string:{py_fmt}")
            except ValueError:
                continue
        return ParsedCell(None, "unparseable")

    return ParsedCell(None, "unparseable")


class NormalizeReport(BaseModel):
    """Diagnostics produced after normalizing one date column."""

    date_column: str
    target_date_format: str
    source_date_format: str
    source_matches_target_format: bool
    total_rows: int
    parsed_rows: int
    unparseable_rows: int
    unparseable_samples: list[str] = Field(default_factory=list)


_KIND_DESC: dict[str, str] = {
    "datetime_cell": "datetime_cell (Excel cell has a date type)",
    "excel_serial": "excel_serial (cell stores a number without date formatting)",
}


def _describe_kind(kind: str) -> str:
    if kind.startswith("string:"):
        return kind[len("string:") :]
    return _KIND_DESC.get(kind, kind)


def normalize_column(
    values: Iterable[object],
    *,
    date_column: str,
    target_date_format: str,
) -> tuple[list[str | None], NormalizeReport]:
    """Normalize one date column into strings using ``target_date_format``."""
    vals_list = list(values)
    parsed = [parse_cell_date(v) for v in vals_list]

    out: list[str | None] = [
        p.date.strftime(target_date_format) if p.date is not None else None for p in parsed
    ]

    kind_counts = Counter(p.source_kind for p in parsed if p.date is not None)
    if not kind_counts:
        source_date_format = "unknown (no value parsed as a date)"
    elif len(kind_counts) == 1:
        kind = next(iter(kind_counts))
        source_date_format = _describe_kind(kind)
    else:
        ordered = sorted(kind_counts.items(), key=lambda kv: kv[1], reverse=True)
        names = ", ".join(_describe_kind(k) for k, _ in ordered)
        source_date_format = f"mixed ({names})"

    source_matches_target_format = (
        len(kind_counts) == 1
        and next(iter(kind_counts)) == f"string:{target_date_format}"
    )
    unparseable = [repr(v) for v, p in zip(vals_list, parsed, strict=True) if p.date is None]

    report = NormalizeReport(
        date_column=date_column,
        target_date_format=target_date_format,
        source_date_format=source_date_format,
        source_matches_target_format=source_matches_target_format,
        total_rows=len(vals_list),
        parsed_rows=sum(1 for p in parsed if p.date is not None),
        unparseable_rows=sum(1 for p in parsed if p.date is None),
        unparseable_samples=unparseable[:5],
    )
    return out, report
