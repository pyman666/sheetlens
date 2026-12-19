"""Cell normalization helpers shared by engines."""

from __future__ import annotations

import math
from datetime import date, datetime
from typing import Any

import pandas as pd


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


def is_nullish(value: object) -> bool:
    """Return True for None / NaN / NaT / blank strings."""
    if value is None:
        return True
    try:
        if pd.isna(value):
            return True
    except (TypeError, ValueError):
        pass
    return isinstance(value, str) and not value.strip()


def clean_cell(value: object) -> object:
    """Normalize a cell for JSON-friendly output."""
    if is_nullish(value):
        return None
    value = _py_scalar(value)
    if is_nullish(value):
        return None
    return value


def to_number(value: object) -> int | float | None:
    """Convert a cell to int/float; null or non-numeric values become None."""
    if is_nullish(value):
        return None
    value = _py_scalar(value)
    if isinstance(value, bool):
        return int(value)
    if isinstance(value, (int, float)):
        if isinstance(value, float):
            if not math.isfinite(value):
                return None
            if value.is_integer():
                return int(value)
        return value
    if isinstance(value, str):
        text = value.strip().replace(",", "")
        if not text:
            return None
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
    """Normalize an identifier cell: blanks -> None, numeric IDs -> str."""
    if is_nullish(value):
        return None
    value = _py_scalar(value)
    if is_nullish(value) or isinstance(value, bool):
        return None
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
        try:
            iso = value.isoformat()
            if isinstance(iso, str) and iso.endswith("T00:00:00"):
                return iso[:10]
            if isinstance(iso, str):
                return iso
        except Exception:
            pass
    text = str(value).strip()
    return text or None
