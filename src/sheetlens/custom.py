"""Config, executor protocol, and deterministic extraction for custom sheets."""

from __future__ import annotations

from dataclasses import dataclass
from typing import Any, Literal, Protocol

from pydantic import BaseModel, ConfigDict

from .errors import ExtractionFailure


class CustomExecutor(Protocol):
    """Caller-implemented extractor for irregular multi-section sheets."""

    def build_skeleton(self, raw: bytes, *, sheet: int | str = 1) -> str: ...

    async def execute(self, plan: Any, raw: bytes, *, sheet: int | str = 1) -> list[Any]: ...

    def try_python(self, raw: bytes, *, sheet: int | str = 1) -> tuple[list[Any], str | None] | list[Any] | None:
        return None


@dataclass
class CustomExcelConfig:
    """Configuration for a Python-first + LLM-planned custom sheet extractor."""

    label: str
    plan_schema: type[BaseModel]
    row_schema: type[BaseModel]
    plan_prompt: str
    executor: CustomExecutor
    sheet: int | str = 1

    def __post_init__(self) -> None:
        if not isinstance(self.label, str) or not self.label.strip():
            raise ValueError("CustomExcelConfig.label must not be empty")


class CustomExtractionResult(BaseModel):
    """Result of custom sheet extraction (Python-first or LLM-planned)."""

    model_config = ConfigDict(extra="forbid")

    rows: list[Any]
    via: Literal["python", "llm_repair"] = "python"
    notice: str | None = None
    plan: Any = None


def _validate_custom_rows(rows: list[Any], row_schema: type[BaseModel]) -> list[Any]:
    return [row if isinstance(row, row_schema) else row_schema.model_validate(row) for row in rows]


def try_extract_custom(
    raw: bytes,
    config: CustomExcelConfig,
) -> tuple[list[Any], str | None]:
    """Run the deterministic Python path of ``config.executor``, if available."""
    try_python = getattr(config.executor, "try_python", None)
    if try_python is None:
        raise ExtractionFailure("Custom executor has no deterministic try_python path")
    result = try_python(raw, sheet=config.sheet)
    rows, notice = result if isinstance(result, tuple) else (result, None)
    if rows is None:
        raise ExtractionFailure("Deterministic custom extraction produced 0 rows")
    materialized = list(rows)
    if not materialized:
        raise ExtractionFailure("Deterministic custom extraction produced 0 rows")
    return _validate_custom_rows(materialized, config.row_schema), notice
