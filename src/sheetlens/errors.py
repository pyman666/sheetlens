"""Structured errors for deterministic Excel extraction."""

from __future__ import annotations

from typing import Any


class ExcelExtractError(Exception):
    """Base error for sheetlens."""


class ExtractionError(ExcelExtractError):
    """Base error for failures encountered while reading/extracting a workbook."""

    def __init__(self, reason: str, ctx: dict[str, Any] | None = None):
        self.reason = reason
        self.ctx = ctx or {}
        super().__init__(reason)


class ExtractionFailure(ExtractionError):
    """The workbook could be read, but the current config could not extract rows.

    ``reason`` is human-readable; ``ctx`` carries structured diagnostics that a
    caller (or an optional LLM repair loop) can use to propose a new config.
    """


class WorkbookReadError(ExtractionError):
    """The workbook itself could not be read (corrupt file, bad sheet, ...)."""


class ConfigError(ValueError):
    """A config or serialized spec is invalid."""
