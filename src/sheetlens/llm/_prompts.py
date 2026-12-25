"""Shared prompt and failure-formatting helpers for the optional LLM layer."""

from __future__ import annotations

from typing import Any

from ..errors import ExtractionError, ExtractionFailure

_LANGUAGE_NAMES = {
    "zh": "中文",
    "zh-cn": "中文",
    "zh-hans": "中文",
    "en": "English",
    "en-us": "English",
}


def _language_section(code: str) -> str:
    if code.strip().lower().startswith("en"):
        return (
            "# User-facing prose\n"
            "Write user-facing summaries and explanations in English; keep them short "
            "and do not output JSON or technical details."
        )
    name = _LANGUAGE_NAMES.get(code.strip().lower(), code.strip())
    return f"# 面向用户的说明\n请使用{name}书写面向用户的总结与解释，保持简短；不要输出 JSON 或技术细节。"


def _default_is_repairable(failure: BaseException | str) -> bool:
    if isinstance(failure, ExtractionFailure):
        return failure.repairable
    return True


def _failure_details(failure: BaseException | str) -> tuple[str, dict[str, Any]]:
    if isinstance(failure, ExtractionError):
        reason = failure.reason
        ctx = dict(getattr(failure, "ctx", None) or {})
    elif isinstance(failure, BaseException):
        reason = str(failure) or type(failure).__name__
        raw_ctx = getattr(failure, "ctx", None)
        ctx = dict(raw_ctx) if isinstance(raw_ctx, dict) else {}
    elif isinstance(failure, str):
        reason = failure.strip()
        ctx = {}
    else:
        raise TypeError("failure must be an exception or a reason string")
    reason = str(reason).strip()
    if not reason:
        raise ValueError("failure reason must not be empty")
    return reason, ctx
