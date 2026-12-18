"""Base schema for config-delta overrides.

Overrides describe structural changes only (header rows, regexes, filters,
renames). Data extraction is always performed by the deterministic engine.
"""

from __future__ import annotations

from pydantic import BaseModel, ConfigDict, Field


class ConfigOverride(BaseModel):
    """A minimal, serializable structural change proposed against a config."""

    model_config = ConfigDict(extra="forbid")

    reason: str = Field(..., min_length=1, description="Why this structural change is proposed")
