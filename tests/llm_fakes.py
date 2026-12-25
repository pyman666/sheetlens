"""Shared scripted chat client helpers for optional LLM tests."""

from __future__ import annotations

import copy
import json
from typing import Any

from sheetlens.llm import ChatResponse, ToolCall


def call(name: str, arguments: dict[str, Any] | str | None = None) -> ToolCall:
    if arguments is None:
        raw = "{}"
    elif isinstance(arguments, str):
        raw = arguments
    else:
        raw = json.dumps(arguments, ensure_ascii=False)
    return ToolCall(name=name, arguments=raw)


def tool_response(*calls: ToolCall, content: str = "") -> ChatResponse:
    return ChatResponse(content=content, tool_calls=list(calls))


class ScriptedChatClient:
    """Async test client returning queued responses and recording every call."""

    def __init__(self, responses: list[ChatResponse | Exception] | None = None):
        self._responses = list(responses or [])
        self.calls: list[dict[str, Any]] = []

    async def complete(self, messages, tools=None, *, on_text=None):
        self.calls.append(
            {
                "messages": copy.deepcopy(messages),
                "tools": copy.deepcopy(tools),
                "on_text": on_text,
            }
        )
        if not self._responses:
            raise AssertionError("unexpected extra LLM call")
        response = self._responses.pop(0)
        if isinstance(response, Exception):
            raise response
        if not isinstance(response, ChatResponse):
            raise TypeError(f"scripted response must be ChatResponse, got {type(response).__name__}")
        return response


def tool_messages(call_record: dict[str, Any]) -> list[dict[str, Any]]:
    return [m for m in call_record["messages"] if m.get("role") == "tool"]
