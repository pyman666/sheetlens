"""Cell normalization helpers shared by engines."""

from __future__ import annotations

import math
import re
from datetime import date, datetime
from typing import Any

import pandas as pd

EXCEL_ERRORS: frozenset[str] = frozenset(
    {
        "#N/A",
        "#VALUE!",
        "#REF!",
        "#DIV/0!",
        "#NAME?",
        "#NUM!",
        "#NULL!",
        "#SPILL!",
        "#CALC!",
        "#FIELD!",
        "#BLOCKED!",
        "#BUSY!",
        "#UNKNOWN!",
        "#CONNECT!",
        "#GETTING_DATA",
    }
)

_EN_US_COMMA_NUM_RE = re.compile(r"^[+-]?\d{1,3}(?:,\d{3})+(?:\.\d+)?$")


def _py_scalar(value: Any) -> Any:
    """Convert numpy scalar values to plain Python values when possible."""
    if isinstance(value, (str, bytes)):
        return value
    item = getattr(value, "item", None)
    if callable(item):
        try:
            return item()
        except (TypeError, ValueError):
            return value
    return value


def is_excel_error(value: object) -> bool:
    """Return True when ``value`` is a known Excel formula error token."""
    return isinstance(value, str) and value.strip() in EXCEL_ERRORS


def is_nullish(value: object) -> bool:
    """Return True for None / NaN / NaT / blank strings / Excel error tokens."""
    if value is None:
        return True
    if isinstance(value, str):
        stripped = value.strip()
        return not stripped or stripped in EXCEL_ERRORS
    try:
        if pd.isna(value):
            return True
    except (TypeError, ValueError):
        pass
    return False


def _iso_text(value: object) -> str | None:
    """Return an ISO string, omitting a midnight time part (T00:00:00)."""
    isoformat = getattr(value, "isoformat", None)
    if not callable(isoformat):
        return None
    try:
        text = isoformat()
    except (TypeError, ValueError):
        return None
    if not isinstance(text, str):
        return None
    return text[:-9] if text.endswith("T00:00:00") else text


def clean_cell(value: object) -> object:
    """Normalize a cell for JSON-friendly output."""
    if is_nullish(value):
        return None
    value = _py_scalar(value)
    if is_nullish(value):
        return None
    return value


def to_json_value(value: object) -> object:
    """Recursively normalize output values to JSON-safe Python primitives.

    Dates and pandas timestamps become ISO strings (date-only at midnight),
    numpy scalars become Python scalars, non-finite floats and NaT become
    ``None``, and bytes are decoded as UTF-8.
    """
    if isinstance(value, dict):
        return {str(key): to_json_value(item) for key, item in value.items()}
    if isinstance(value, (list, tuple)):
        return [to_json_value(item) for item in value]
    if value is None:
        return None
    value = _py_scalar(value)
    if is_nullish(value):
        return None
    if isinstance(value, bool):
        return value
    if isinstance(value, (int, str)):
        return value
    if isinstance(value, bytes):
        return value.decode("utf-8", errors="replace")
    if isinstance(value, float):
        return value if math.isfinite(value) else None
    if isinstance(value, (date, datetime)):
        return _iso_text(value) or str(value)
    iso = _iso_text(value)
    if iso is not None:
        return iso
    return str(value)


def to_number(value: object) -> int | float | None:
    """Convert a cell to int/float; null or non-numeric values become None.

    Comma-grouped strings must use strict en-US thousands grouping
    (e.g. ``1,250`` or ``-1,250.5``); ambiguous strings such as ``12,34``
    or ``1.234,5`` return ``None``.
    """
    if is_nullish(value):
        return None
    value = _py_scalar(value)
    if isinstance(value, bool):
        return None
    if isinstance(value, (int, float)):
        if isinstance(value, float):
            if not math.isfinite(value):
                return None
            if value.is_integer():
                return int(value)
        return value
    if isinstance(value, str):
        text = value.strip()
        if not text or "_" in text:
            return None
        if "," in text:
            if not _EN_US_COMMA_NUM_RE.fullmatch(text):
                return None
            text = text.replace(",", "")
        try:
            return int(text)
        except ValueError:
            try:
                parsed = float(text)
            except ValueError:
                return None
            return parsed if math.isfinite(parsed) else None
    return None


def to_id_value(value: object) -> object:
    """Normalize an identifier cell: blanks -> None, strings trimmed, numeric IDs -> str."""
    if is_nullish(value):
        return None
    value = _py_scalar(value)
    if is_nullish(value) or isinstance(value, bool):
        return None
    if isinstance(value, str):
        text = value.strip()
        return text or None
    if isinstance(value, float):
        if not math.isfinite(value):
            return None
        if value.is_integer():
            return str(int(value))
        return str(value)
    if isinstance(value, int):
        return str(value)
    return value


def header_text(value: object) -> str | None:
    """Normalize a header cell to a trimmed string.

    Date/datetime values use ISO text; midnight datetimes drop the time part.
    """
    if is_nullish(value):
        return None
    value = _py_scalar(value)
    if is_nullish(value):
        return None
    if isinstance(value, (datetime, date)) or hasattr(value, "isoformat"):
        iso = _iso_text(value)
        if iso is not None:
            return iso
    text = str(value).strip()
    return text or None
