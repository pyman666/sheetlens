"""Internal helpers for validating and renaming column maps."""

from __future__ import annotations

from collections.abc import Mapping


def validate_mapping(mapping: Mapping[str, str], *, what: str) -> None:
    """Reject non-mappings, empty column maps, and blank keys/values."""
    if not isinstance(mapping, Mapping):
        raise ValueError(f"{what} must be a mapping, got {type(mapping).__name__}")
    if not mapping:
        raise ValueError(f"{what} must not be empty")
    for key, value in mapping.items():
        if not isinstance(key, str) or not key.strip():
            raise ValueError(f"{what} keys must be non-empty strings, got {key!r}")
        if not isinstance(value, str) or not value.strip():
            raise ValueError(f"{what} values must be non-empty strings, got {value!r}")


def rename_mapping(
    mapping: Mapping[str, str],
    rename: Mapping[str, str],
    *,
    what: str,
) -> dict[str, str]:
    """Apply a rename map without silently dropping or merging columns.

    Unknown source keys are rejected so a stale repair proposal fails loudly
    instead of being partially applied.
    """
    if not isinstance(rename, Mapping):
        raise ValueError(f"{what} rename must be a mapping, got {type(rename).__name__}")
    unknown = sorted(set(rename) - set(mapping))
    if unknown:
        raise ValueError(f"{what} rename refers to unknown keys: {unknown}")

    renamed: dict[str, str] = {}
    for expected, value in mapping.items():
        actual = rename.get(expected, expected)
        if not actual.strip():
            raise ValueError(f"{what} rename produced an empty column name for {expected!r}")
        if actual in renamed:
            raise ValueError(
                f"{what} rename maps multiple columns to {actual!r}; "
                "renames must keep column names unique"
            )
        renamed[actual] = value
    return renamed
