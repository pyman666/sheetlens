"""Shared result models."""

from __future__ import annotations

from typing import Any, Literal

from pydantic import BaseModel, ConfigDict, Field


class ExtractionResult(BaseModel):
    """Deterministic extraction result.

    ``via`` records how rows were produced. The core engine always uses
    ``"python"``; an optional repair loop may return ``"llm_repair"``.
    """

    model_config = ConfigDict(extra="forbid")

    rows: list[dict[str, Any]]
    via: Literal["python", "llm_repair"] = "python"
    meta: dict[str, Any] = Field(default_factory=dict)
