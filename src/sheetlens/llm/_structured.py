"""Provider-neutral structured output helper over :class:`ChatClient`."""

from __future__ import annotations

import asyncio
import json
import re
from collections.abc import Awaitable, Callable, Mapping, Sequence
from contextlib import nullcontext
from typing import Any, TypeVar

from pydantic import BaseModel, ValidationError

from .._validation import validate_positive_int
from ..errors import LLMClientError, LLMGenerationError
from ._loop import (
    _ask,
    _check_timeout,
    _ensure_chat_client,
    _text_emitter,
    tool_definition,
)
from ._protocol import ChatClient

T = TypeVar("T", bound=BaseModel)


class _FenceFilter:
    """Forward prose deltas while buffering ```` ``` ```` code fences for fallback JSON parsing."""

    def __init__(self, emit: Callable[[str], Awaitable[None]] | None) -> None:
        self._emit = emit
        self._in_fence = False
        self._fence_buf: list[str] = []
        self._tail = ""

    async def feed(self, token: str) -> None:
        if self._in_fence:
            self._fence_buf.append(token)
            acc = "".join(self._fence_buf)
            tail = acc[-30:] if len(acc) > 30 else acc
            close_pos = tail.rfind("```")
            if close_pos != -1:
                abs_pos = len(acc) - len(tail) + close_pos
                self._fence_buf = [acc[:abs_pos]]
                self._in_fence = False
                after = acc[abs_pos + 3 :]
                if after.strip() and self._emit is not None:
                    await self._emit(after)
            return

        combined = self._tail + token
        open_idx = combined.find("```")
        if open_idx != -1:
            before = combined[:open_idx]
            if before and self._emit is not None:
                await self._emit(before)
            self._in_fence = True
            self._fence_buf = []
            self._tail = ""
            return

        safe = combined[:-3] if len(combined) > 3 else ""
        if safe and self._emit is not None:
            await self._emit(safe)
        self._tail = combined[-3:] if len(combined) >= 3 else combined

    async def flush(self) -> None:
        if not self._in_fence and self._tail.strip() and self._emit is not None:
            await self._emit(self._tail)
        self._tail = ""

    @property
    def fenced_text(self) -> str:
        return "".join(self._fence_buf)


def _extract_from_text(text: str, schema: type[T]) -> T | None:
    cleaned = re.sub(r"^json\s*", "", text.strip(), flags=re.IGNORECASE)
    if not cleaned:
        return None
    try:
        return schema.model_validate_json(cleaned)
    except ValidationError:
        pass
    try:
        decoder = json.JSONDecoder()
        obj, end_idx = decoder.raw_decode(cleaned)
        if end_idx > len(cleaned) * 0.8:
            return schema.model_validate(obj)
    except (json.JSONDecodeError, ValidationError):
        pass
    match = re.search(r"```(?:json)?\s*(.*?)\s*```", text, re.DOTALL | re.IGNORECASE)
    if match:
        try:
            return schema.model_validate_json(match.group(1))
        except ValidationError:
            pass
    return None


async def complete_structured(
    messages: Sequence[Mapping[str, Any]],
    schema: type[T],
    *,
    client: ChatClient,
    tool_name: str = "output_plan",
    tool_description: str = "Output the structured plan matching the schema.",
    prose_instruction: str | None = None,
    max_attempts: int = 3,
    timeout: float | None = None,
    on_text: Callable[[str], Any] | None = None,
) -> T:
    """Ask ``client`` to emit a validated ``schema`` instance via tool calling.

    Assistant prose streams to ``on_text`` with code-fence suppression; the
    structured object is read from tool-call arguments (or a fenced JSON
    fallback) and validated with Pydantic, retrying with error feedback up to
    ``max_attempts`` turns.
    """
    client = _ensure_chat_client(client)
    max_attempts = validate_positive_int(max_attempts, "max_attempts")
    timeout = _check_timeout(timeout)
    emit_text = _text_emitter(on_text)

    tool = tool_definition(tool_name, tool_description, schema.model_json_schema())
    working: list[dict[str, Any]] = [dict(m) for m in messages]
    if prose_instruction:
        working.append({"role": "system", "content": prose_instruction})

    attempts: list[dict[str, Any]] = []
    timer: asyncio.Timeout | None = asyncio.timeout(timeout) if timeout is not None else None
    timeout_cm = timer if timer is not None else nullcontext()

    try:
        async with timeout_cm:
            for turn in range(1, max_attempts + 1):
                fence = _FenceFilter(emit_text)
                try:
                    response = await _ask(
                        client,
                        working,
                        [tool],
                        fence.feed if emit_text is not None else None,
                    )
                except LLMClientError as exc:
                    if not exc.attempts:
                        exc.attempts = list(attempts)
                    raise
                await fence.flush()

                error_msg = "model did not emit a valid structured tool call"
                if response.tool_calls:
                    raw_args = response.tool_calls[0].arguments
                    try:
                        return schema.model_validate_json(raw_args)
                    except ValidationError as exc:
                        error_msg = f"schema validation failed: {exc}"

                fallback_source = fence.fenced_text or response.content
                parsed = _extract_from_text(fallback_source, schema)
                if parsed is not None:
                    return parsed

                attempts.append({"turn": turn, "ok": False, "error": error_msg[:1000]})
                if response.tool_calls:
                    call = response.tool_calls[0]
                    working.append(
                        {
                            "role": "assistant",
                            "content": response.content or None,
                            "tool_calls": [
                                {
                                    "id": call.id,
                                    "type": "function",
                                    "function": {"name": call.name, "arguments": call.arguments},
                                }
                            ],
                        }
                    )
                    working.append(
                        {
                            "role": "tool",
                            "tool_call_id": call.id,
                            "content": json.dumps({"ok": False, "error": error_msg}, ensure_ascii=False),
                        }
                    )
                else:
                    working.append({"role": "assistant", "content": response.content})
                    working.append(
                        {
                            "role": "user",
                            "content": (
                                f"Please call `{tool_name}` with a valid JSON object matching the schema. "
                                f"Error: {error_msg}"
                            ),
                        }
                    )

            raise LLMGenerationError(
                f"structured output did not pass {schema.__name__} validation after {max_attempts} attempts",
                attempts,
            )
    except TimeoutError as exc:
        if timer is not None and timer.expired():
            raise LLMGenerationError(f"structured completion timed out after {timeout:g} seconds", attempts) from exc
        raise LLMClientError(f"chat client timed out: {exc}", attempts=attempts) from exc
