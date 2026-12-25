"""Structured errors for deterministic Excel extraction and optional LLM helpers."""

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

    ``reason`` is human-readable; ``ctx`` carries structured diagnostics.
    ``repairable`` is False for data-quality failures such as duplicate ids;
    repair loops re-raise those without calling the model.
    """

    def __init__(
        self,
        reason: str,
        ctx: dict[str, Any] | None = None,
        *,
        repairable: bool = True,
    ):
        self.repairable = bool(repairable)
        super().__init__(reason, ctx)


class WorkbookReadError(ExtractionError):
    """The workbook itself could not be read (corrupt file, bad sheet, ...)."""


class LLMError(ExcelExtractError):
    """Base error for the optional LLM layer."""

    def __init__(self, reason: str, attempts: list[dict[str, Any]] | None = None):
        self.reason = reason
        self.attempts = list(attempts or [])
        super().__init__(reason)


class LLMClientError(LLMError):
    """The injected chat client failed or returned an unusable response."""


class LLMGenerationError(LLMError):
    """The optional LLM layer could not produce a validated spec."""


class LLMRepairError(LLMError):
    """The optional LLM repair loop could not make the config parse."""
