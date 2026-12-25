"""Deterministic date probing and normalization."""

from __future__ import annotations

import math
import re
from collections import Counter
from collections.abc import Iterable
from dataclasses import dataclass
from datetime import date, datetime, timedelta
from typing import Any

from pydantic import BaseModel, Field

# Excel serial dates use an epoch of 1899-12-30 (accounting for the 1900 leap-year bug).
_EXCEL_EPOCH: date = date(1899, 12, 30)
# Accepted serial-date range: 1970-01-01 to 2100-12-31 (serials 25569..73415).
# Four-digit values such as 2026 stay ordinary numbers.
_EXCEL_SERIAL_MIN_DATE: date = date(1970, 1, 1)
_EXCEL_SERIAL_MAX_DATE: date = date(2100, 12, 31)
_EXCEL_SERIAL_MIN: int = (_EXCEL_SERIAL_MIN_DATE - _EXCEL_EPOCH).days  # 25569
_EXCEL_SERIAL_MAX: int = (_EXCEL_SERIAL_MAX_DATE - _EXCEL_EPOCH).days  # 73415


def excel_serial_window() -> dict[str, object]:
    """Describe the accepted Excel serial-date window for diagnostics."""
    return {
        "min_serial": _EXCEL_SERIAL_MIN,
        "max_serial": _EXCEL_SERIAL_MAX,
        "min_date": _EXCEL_SERIAL_MIN_DATE.isoformat(),
        "max_date": _EXCEL_SERIAL_MAX_DATE.isoformat(),
    }


_ALLOWED_STRFTIME_DIRECTIVES = frozenset("aAbBcdDFHIjmMpRSTUwWxXyYZfzGVu%")
_STRFTIME_DIRECTIVE_RE = re.compile(r"%([A-Za-z%])")


def validate_date_format(value: str) -> str:
    """Validate a Python strftime format and return it unchanged."""
    if not isinstance(value, str) or not value.strip():
        raise ValueError("date_format must be a non-empty strftime format string")
    directives = _STRFTIME_DIRECTIVE_RE.findall(value)
    if not directives or any(directive not in _ALLOWED_STRFTIME_DIRECTIVES for directive in directives):
        raise ValueError("date_format must be a valid strftime format")
    if "%" in _STRFTIME_DIRECTIVE_RE.sub("", value):
        raise ValueError("date_format contains an invalid '%' directive")
    try:
        datetime.now().strftime(value)
    except (ValueError, TypeError) as exc:
        raise ValueError(f"Invalid date_format: {exc}") from exc
    return value


_STRING_FORMATS: list[tuple[str, re.Pattern[str]]] = [
    (
        "%Y-%m-%d %H:%M:%S",
        re.compile(r"^(\d{4}-\d{1,2}-\d{1,2})[ T](\d{1,2}:\d{2}:\d{2})(?:\.\d+)?(?:Z|[+-]\d{2}:?\d{2})?$"),
    ),
    (
        "%Y/%m/%d %H:%M:%S",
        re.compile(r"^(\d{4}/\d{1,2}/\d{1,2})[ T](\d{1,2}:\d{2}:\d{2})(?:\.\d+)?(?:Z|[+-]\d{2}:?\d{2})?$"),
    ),
    ("%Y-%m-%d", re.compile(r"^\d{4}-\d{1,2}-\d{1,2}$")),
    ("%Y/%m/%d", re.compile(r"^\d{4}/\d{1,2}/\d{1,2}$")),
    ("%Y.%m.%d", re.compile(r"^\d{4}\.\d{1,2}\.\d{1,2}$")),
    ("%Y%m%d", re.compile(r"^\d{8}$")),
    ("%d/%m/%Y", re.compile(r"^\d{1,2}/\d{1,2}/\d{4}$")),
    ("%m/%d/%Y", re.compile(r"^\d{1,2}/\d{1,2}/\d{4}$")),
    ("%Y年%m月%d日", re.compile(r"^\d{4}年\d{1,2}月\d{1,2}日$")),
]
_AMBIGUOUS_DMY_RE = re.compile(r"^(\d{1,2})/(\d{1,2})/(\d{4})$")


def _is_ambiguous_dmy(value: object) -> bool:
    """True when a d/m/Y string is also a valid m/d/Y string for a different date."""
    if not isinstance(value, str):
        return False
    match = _AMBIGUOUS_DMY_RE.fullmatch(value.strip())
    if match is None:
        return False
    first, second = int(match.group(1)), int(match.group(2))
    return first != second and 1 <= first <= 12 and 1 <= second <= 12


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
            match = rgx.match(text)
            if not match:
                continue
            candidate = f"{match.group(1)} {match.group(2)}" if match.lastindex == 2 else text
            try:
                return ParsedCell(
                    datetime.strptime(candidate, py_fmt).date(),
                    f"string:{py_fmt}",
                )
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
    ambiguous_rows: int = 0
    ambiguous_samples: list[str] = Field(default_factory=list)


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

    out: list[str | None] = [p.date.strftime(target_date_format) if p.date is not None else None for p in parsed]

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

    source_matches_target_format = len(kind_counts) == 1 and next(iter(kind_counts)) == f"string:{target_date_format}"
    unparseable = [repr(v) for v, p in zip(vals_list, parsed, strict=True) if p.date is None]
    ambiguous = [repr(v) for v in vals_list if _is_ambiguous_dmy(v)]

    report = NormalizeReport(
        date_column=date_column,
        target_date_format=target_date_format,
        source_date_format=source_date_format,
        source_matches_target_format=source_matches_target_format,
        total_rows=len(vals_list),
        parsed_rows=sum(1 for p in parsed if p.date is not None),
        unparseable_rows=sum(1 for p in parsed if p.date is None),
        unparseable_samples=unparseable[:5],
        ambiguous_rows=len(ambiguous),
        ambiguous_samples=ambiguous[:5],
    )
    return out, report


def date_columns(xl: Any, header_row_1b: int) -> list[tuple[int, str]]:
    """Return ``(col_index_0b, iso_date)`` for all visible date cells on a 1-based row."""
    mat = xl.matrix_filled
    if not (1 <= header_row_1b <= mat.shape[0]):
        return []
    row = mat[header_row_1b - 1]
    hidden_cols: set[int] = getattr(xl, "hidden_cols_0b", set())
    out: list[tuple[int, str]] = []
    for j, cell in enumerate(row):
        if j in hidden_cols:
            continue
        parsed = parse_cell_date(cell)
        if parsed.date is not None:
            out.append((j, parsed.date.isoformat()))
    return out
