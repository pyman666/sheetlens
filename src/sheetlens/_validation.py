"""Shared validation helpers for sheet selectors, counts, and header blocks."""

from __future__ import annotations

from typing import Any


def validate_positive_int(value: Any, name: str) -> int:
    """Validate that ``value`` is a strict positive integer (rejecting booleans)."""
    if isinstance(value, bool) or not isinstance(value, int) or value < 1:
        raise ValueError(f"{name} must be a positive integer, got {value!r}")
    return value


def validate_sheet_selector(sheet: Any, *, allow_none: bool = False) -> int | str | None:
    """Validate a 1-based sheet index or non-empty sheet name."""
    if sheet is None and allow_none:
        return None
    if isinstance(sheet, bool) or not isinstance(sheet, (int, str)):
        suffix = ", or None" if allow_none else ""
        raise ValueError(f"sheet must be a 1-based positive integer or a non-empty sheet name{suffix}, got {sheet!r}")
    if isinstance(sheet, int) and sheet < 1:
        raise ValueError("sheet index must be a 1-based positive integer")
    if isinstance(sheet, str) and not sheet.strip():
        raise ValueError("sheet name must not be empty")
    return sheet


def validate_block_rows(block: dict[str, int] | None) -> dict[str, int] | None:
    """Validate multi-level header block dimension names and row uniqueness."""
    if block is None:
        return None
    for name in block:
        if not name.strip():
            raise ValueError("block dimension names must not be empty")
    rows = list(block.values())
    if len(rows) != len(set(rows)):
        raise ValueError(f"block row numbers must be unique: {block}")
    return block
