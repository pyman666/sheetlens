"""Optional Python-first + LLM-planned extraction for custom sheet configs."""

from __future__ import annotations

import asyncio
import inspect
from collections.abc import Callable, Sequence
from typing import Any

from ..custom import CustomExcelConfig, CustomExtractionResult, _validate_custom_rows, try_extract_custom
from ..errors import ExtractionFailure
from ._loop import _check_on_text, _check_positive_int, _check_timeout, _ensure_chat_client
from ._protocol import ChatClient
from ._structured import complete_structured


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


async def extract_custom_with_plan(
    raw: bytes,
    config: CustomExcelConfig,
    *,
    client: ChatClient,
    feedback: str | None = None,
    context_sections: Sequence[str] = (),
    tool_name: str = "output_plan",
    tool_description: str = "Output the structured parsing plan matching the schema.",
    prose_instruction: str | None = None,
    max_attempts: int = 3,
    timeout: float | None = None,
    on_text: Callable[[str], Any] | None = None,
    on_event: Callable[[str, dict[str, Any]], Any] | None = None,
) -> CustomExtractionResult:
    """Run ``config.executor.try_python`` first, falling back to structured LLM planning."""
    _ensure_chat_client(client)
    max_attempts = _check_positive_int(max_attempts, "max_attempts")
    timeout = _check_timeout(timeout)
    _check_on_text(on_text)

    sheet = config.sheet
    python_failure: str | None = None

    if feedback is None and getattr(config.executor, "try_python", None) is not None:
        try:
            rows, notice = await asyncio.to_thread(try_extract_custom, raw, config)
            if notice:
                await _emit_event(on_event, "python_notice", {"notice": notice})
            return CustomExtractionResult(rows=rows, via="python", notice=notice)
        except ExtractionFailure as exc:
            if not exc.repairable:
                raise
            python_failure = exc.reason

        await _emit_event(on_event, "llm_repair", {"reason": python_failure})

    skeleton = await asyncio.to_thread(config.executor.build_skeleton, raw, sheet=sheet)
    user_parts = [skeleton]
    if feedback:
        user_parts.append(f"# Feedback\n{feedback}")
    if python_failure:
        user_parts.append(f"# Deterministic extraction failure\n{python_failure}")

    system_parts = [config.plan_prompt]
    for section in context_sections:
        if isinstance(section, str) and section.strip():
            system_parts.append(section.strip())

    plan = await complete_structured(
        [
            {"role": "system", "content": "\n\n".join(system_parts)},
            {"role": "user", "content": "\n\n".join(user_parts)},
        ],
        config.plan_schema,
        client=client,
        tool_name=tool_name,
        tool_description=tool_description,
        prose_instruction=prose_instruction,
        max_attempts=max_attempts,
        timeout=timeout,
        on_text=on_text,
    )
    rows = await config.executor.execute(plan, raw, sheet=sheet)
    validated = _validate_custom_rows(list(rows), config.row_schema)
    return CustomExtractionResult(rows=validated, via="llm_repair", plan=plan)
