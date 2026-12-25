"""Shared bounded tool-calling loop for the optional LLM layer."""

from __future__ import annotations

import asyncio
import inspect
import json
import math
from collections.abc import Awaitable, Callable, Mapping
from contextlib import nullcontext
from dataclasses import dataclass
from typing import Any, TypeVar

from .._validation import validate_positive_int
from ..errors import LLMClientError
from ._protocol import ChatClient, ChatResponse

T = TypeVar("T")

_NO_STOP = object()

# Structured override fields that may arrive JSON-encoded from a model.
# Other string arguments (regex patterns, column names) are left untouched.
STRUCTURED_TOOL_KEYS = frozenset(
    {
        "block",
        "col_filter_blocks",
        "column_map",
        "column_overrides",
        "column_rename",
        "id_rename",
        "row_filter_blocks",
        "var_header_rows",
    }
)


@dataclass
class ToolOutcome:
    """Result of executing one tool call.

    ``result`` is serialized back to the model unless ``stop`` or ``abort`` is
    set. When ``stop`` is set, the loop returns it immediately without another
    model call. When ``abort`` is set, the loop raises that exception
    immediately.
    """

    result: dict[str, Any]
    stop: Any = _NO_STOP
    abort: BaseException | None = None


ToolHandler = Callable[[dict[str, Any]], Awaitable[ToolOutcome]]
ErrorFactory = Callable[[str, list[dict[str, Any]]], Exception]


def tool_definition(name: str, description: str, parameters: dict[str, Any]) -> dict[str, Any]:
    """Build an OpenAI-compatible function tool definition."""
    return {
        "type": "function",
        "function": {
            "name": name,
            "description": description,
            "parameters": parameters,
        },
    }


def _ensure_chat_client(client: Any) -> ChatClient:
    if not callable(getattr(client, "complete", None)):
        raise TypeError("client must implement ChatClient.complete(messages, tools, *, on_text=None)")
    return client


async def _emit_event(
    on_event: Callable[[str, dict[str, Any]], Any] | None,
    event_type: str,
    payload: dict[str, Any],
) -> None:
    if on_event is None:
        return
    pending = on_event(event_type, payload)
    if inspect.isawaitable(pending):
        await pending


def _check_timeout(value: Any) -> float | None:
    if value is None:
        return None
    if isinstance(value, bool) or not isinstance(value, (int, float)):
        raise ValueError(f"timeout must be a positive number of seconds or None, got {value!r}")
    seconds = float(value)
    if not math.isfinite(seconds) or seconds <= 0:
        raise ValueError(f"timeout must be a positive finite number of seconds, got {value!r}")
    return seconds


def _check_on_text(value: Any) -> Callable[[str], Any] | None:
    if value is not None and not callable(value):
        raise TypeError("on_text must be callable or None")
    return value


def _text_emitter(
    on_text: Callable[[str], Any] | None,
) -> Callable[[str], Awaitable[None]] | None:
    callback = _check_on_text(on_text)
    if callback is None:
        return None

    async def emit(text: str) -> None:
        result = callback(text)
        if inspect.isawaitable(result):
            await result

    return emit


def relax_structured_values(args: Mapping[str, Any]) -> dict[str, Any]:
    """Decode JSON-encoded values only for known structured override fields."""
    relaxed: dict[str, Any] = {}
    for key, value in args.items():
        if key in STRUCTURED_TOOL_KEYS and isinstance(value, str):
            text = value.strip()
            if text.startswith(("{", "[")):
                try:
                    relaxed[key] = json.loads(text)
                    continue
                except json.JSONDecodeError:
                    pass
        relaxed[key] = value
    return relaxed


def _decode_arguments(raw: str) -> dict[str, Any]:
    text = (raw or "").strip()
    if not text:
        return {}
    try:
        value = json.loads(text)
        # Some providers double-encode the arguments object.
        if isinstance(value, str):
            value = json.loads(value)
    except json.JSONDecodeError as exc:
        raise ValueError(f"tool arguments were not valid JSON: {exc.msg}") from exc
    if not isinstance(value, dict):
        raise ValueError(f"tool arguments must be a JSON object, got {type(value).__name__}")
    return value


def _assistant_message(response: ChatResponse) -> dict[str, Any]:
    return {
        "role": "assistant",
        "content": response.content or None,
        "tool_calls": [
            {
                "id": call.id,
                "type": "function",
                "function": {"name": call.name, "arguments": call.arguments},
            }
            for call in response.tool_calls
        ],
    }


async def _ask(
    client: ChatClient,
    messages: list[dict[str, Any]],
    tools: list[dict[str, Any]],
    on_text: Callable[[str], Awaitable[None]] | None,
) -> ChatResponse:
    try:
        pending = (
            client.complete(messages, tools) if on_text is None else client.complete(messages, tools, on_text=on_text)
        )
        if not inspect.isawaitable(pending):
            raise LLMClientError(
                "chat client complete() must be async and return ChatResponse or a mapping, "
                f"got {type(pending).__name__}"
            )
        raw = await pending
    except LLMClientError:
        raise
    except TimeoutError:
        raise
    except Exception as exc:
        raise LLMClientError(f"chat client failed: {type(exc).__name__}: {exc}") from exc
    if isinstance(raw, ChatResponse):
        return raw
    if isinstance(raw, Mapping):
        try:
            return ChatResponse.model_validate(raw)
        except Exception as exc:
            raise LLMClientError(f"chat client returned an invalid response: {exc}") from exc
    raise LLMClientError(f"chat client returned {type(raw).__name__}, expected ChatResponse or a mapping")


def _record_attempt(
    name: str,
    args: dict[str, Any] | None,
    payload: dict[str, Any],
) -> dict[str, Any]:
    ok = bool(payload.get("ok"))
    record: dict[str, Any] = {"tool": name, "ok": ok}
    if args is not None:
        record["arguments"] = args
    if not ok:
        error = payload.get("error")
        if isinstance(error, (list, tuple)):
            error = "; ".join(str(item) for item in error)
        record["error"] = str(error or "unknown error")[:1000]
    return record


async def run_tool_loop(
    *,
    client: ChatClient,
    system_prompt: str,
    user_prompt: str,
    tools: list[dict[str, Any]],
    handlers: Mapping[str, ToolHandler],
    max_turns: int,
    max_tool_calls: int,
    timeout: float | None,
    error_factory: ErrorFactory,
    on_text: Callable[[str], Any] | None = None,
) -> T:
    """Run a bounded tool-calling loop until a handler returns ``stop``.

    ``error_factory(message, attempts)`` builds the layer-specific exception
    when the turn, tool-call, or timeout budget is exhausted.
    """
    client = _ensure_chat_client(client)
    max_turns = validate_positive_int(max_turns, "max_turns")
    max_tool_calls = validate_positive_int(max_tool_calls, "max_tool_calls")
    timeout = _check_timeout(timeout)
    emit_text = _text_emitter(on_text)

    attempts: list[dict[str, Any]] = []
    messages: list[dict[str, Any]] = [
        {"role": "system", "content": system_prompt},
        {"role": "user", "content": user_prompt},
    ]
    total_calls = 0
    timer: asyncio.Timeout | None = asyncio.timeout(timeout) if timeout is not None else None
    timeout_cm = timer if timer is not None else nullcontext()

    try:
        async with timeout_cm:
            for turn in range(1, max_turns + 1):
                try:
                    response = await _ask(client, messages, tools, emit_text)
                except LLMClientError as exc:
                    if not exc.attempts:
                        exc.attempts = list(attempts)
                    raise

                if not response.tool_calls:
                    messages.append({"role": "assistant", "content": response.content})
                    raise error_factory(
                        f"model stopped without a validated result on turn {turn}",
                        attempts,
                    )

                messages.append(_assistant_message(response))
                for call in response.tool_calls:
                    if total_calls >= max_tool_calls:
                        raise error_factory(
                            f"tool call limit ({max_tool_calls}) reached without a validated result",
                            attempts,
                        )
                    total_calls += 1

                    handler = handlers.get(call.name)
                    args: dict[str, Any] | None = None
                    outcome: ToolOutcome | None = None
                    try:
                        args = _decode_arguments(call.arguments)
                    except ValueError as exc:
                        payload: dict[str, Any] = {"ok": False, "error": str(exc)}
                    else:
                        if handler is None:
                            payload = {
                                "ok": False,
                                "error": f"unknown tool {call.name!r}",
                            }
                        else:
                            try:
                                outcome = await handler(args)
                                payload = outcome.result
                            except TimeoutError:
                                raise
                            except Exception as exc:
                                payload = {
                                    "ok": False,
                                    "error": f"{type(exc).__name__}: {exc}",
                                }

                    attempts.append(_record_attempt(call.name, args, payload))
                    if outcome is not None and outcome.abort is not None:
                        raise outcome.abort
                    if outcome is not None and outcome.stop is not _NO_STOP:
                        return outcome.stop
                    messages.append(
                        {
                            "role": "tool",
                            "tool_call_id": call.id,
                            "content": json.dumps(payload, ensure_ascii=False, default=str),
                        }
                    )

            raise error_factory(f"no validated result after {max_turns} turns", attempts)
    except TimeoutError as exc:
        if timer is not None and timer.expired():
            raise error_factory(f"LLM tool loop timed out after {timeout:g} seconds", attempts) from exc
        raise LLMClientError(f"chat client timed out: {exc}", attempts=attempts) from exc
