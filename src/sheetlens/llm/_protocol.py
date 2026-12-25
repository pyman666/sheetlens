"""Minimal provider-neutral interface for the optional LLM layer.

Callers adapt their own provider SDK to :class:`ChatClient`. The library ships
no provider SDK wrappers and never stores credentials, model catalogs, or
streaming transport details.
"""

from __future__ import annotations

import json
from collections.abc import Awaitable, Callable, Mapping
from typing import Any, Protocol
from uuid import uuid4

from pydantic import BaseModel, ConfigDict, Field, field_validator


class ToolCall(BaseModel):
    """A normalized function/tool call returned by a model."""

    model_config = ConfigDict(extra="forbid")

    id: str = Field(default_factory=lambda: f"call_{uuid4().hex[:12]}")
    name: str = Field(..., min_length=1)
    arguments: str = "{}"

    @field_validator("id", mode="before")
    @classmethod
    def _validate_id(cls, value: Any) -> str:
        if isinstance(value, str) and value.strip():
            return value.strip()
        return f"call_{uuid4().hex[:12]}"

    @field_validator("name", mode="before")
    @classmethod
    def _validate_name(cls, value: Any) -> Any:
        if isinstance(value, str):
            return value.strip()
        return value

    @field_validator("arguments", mode="before")
    @classmethod
    def _validate_arguments(cls, value: Any) -> str:
        if value is None:
            return "{}"
        if isinstance(value, str):
            return value if value.strip() else "{}"
        if isinstance(value, (dict, list, tuple)):
            return json.dumps(value, ensure_ascii=False)
        return str(value)


class ChatResponse(BaseModel):
    """One model completion: assistant text plus zero or more tool calls."""

    model_config = ConfigDict(extra="forbid")

    content: str = ""
    tool_calls: list[ToolCall] = Field(default_factory=list)

    @field_validator("content", mode="before")
    @classmethod
    def _validate_content(cls, value: Any) -> str:
        if value is None:
            return ""
        return value if isinstance(value, str) else str(value)


class ChatClient(Protocol):
    """Caller-implemented completion interface for the optional LLM layer.

    ``messages`` and ``tools`` use OpenAI Chat Completions-shaped dictionaries.
    ``complete`` performs one model turn and returns the assistant message plus
    any tool calls. The library owns the bounded tool loop, so adapters never
    execute tools or validate extraction results.

    When the caller supplies ``on_text``, a streaming adapter should await it
    for each assistant text delta while still returning the full response.
    Adapters that do not stream may ignore it. ``on_text`` is transport-neutral:
    SSE encoding belongs to the caller's API layer, not to this library.
    """

    async def complete(
        self,
        messages: list[dict[str, Any]],
        tools: list[dict[str, Any]] | None = None,
        *,
        on_text: Callable[[str], Awaitable[None]] | None = None,
    ) -> ChatResponse | Mapping[str, Any]: ...
