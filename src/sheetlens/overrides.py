"""Base schema for config-delta overrides.

Overrides describe structural changes only (header rows, regexes, filters,
renames). Data extraction is always performed by the deterministic engine.
"""

from __future__ import annotations

from pydantic import BaseModel, ConfigDict, Field, field_validator


class ConfigOverride(BaseModel):
    """A minimal, serializable structural change proposed against a config."""

    model_config = ConfigDict(extra="forbid")

    reason: str = Field(..., min_length=1, description="Why this structural change is proposed")

    @field_validator("reason", mode="before")
    @classmethod
    def _non_blank_reason(cls, value: object) -> object:
        if isinstance(value, str):
            value = value.strip()
            if not value:
                raise ValueError("reason must not be blank")
        return value
