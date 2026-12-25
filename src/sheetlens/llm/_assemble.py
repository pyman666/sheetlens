"""Optional LLM config-delta repair for custom sheet specs and multi-sheet assembly."""

from __future__ import annotations

import asyncio
import inspect
import io
import json
from collections.abc import Callable, Mapping, Sequence
from dataclasses import dataclass
from typing import Any

from openpyxl import load_workbook
from pydantic import BaseModel, ValidationError

from ..assembler import (
    AssemblyResult,
    SheetRepairSpec,
    SheetSpec,
    _finalize_assembly,
    _match_all_sheets,
    find_sheet,
)
from ..errors import ExtractionError, ExtractionFailure, LLMRepairError, WorkbookReadError
from ..overrides import ConfigOverride
from ._loop import (
    ToolOutcome,
    _check_on_text,
    _check_positive_int,
    _check_timeout,
    _ensure_chat_client,
    relax_structured_values,
    run_tool_loop,
    tool_definition,
)
from ._protocol import ChatClient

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


@dataclass
class SheetRepairResult:
    """Validated result of :func:`repair_with_spec`."""

    config: Any
    override: ConfigOverride
    rows: list[dict[str, Any]]
    meta: Any = None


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


async def repair_with_spec(
    raw: bytes,
    config: Any,
    failure: BaseException | str,
    spec: SheetRepairSpec,
    *,
    client: ChatClient,
    max_rounds: int = 3,
    max_tool_calls: int | None = None,
    timeout: float | None = None,
    prose_language: str | None = None,
    coordinate_note: str | None = None,
    extra_instructions: str | None = None,
    context_sections: Sequence[str] = (),
    system_sections: Sequence[str] | None = None,
    is_repairable: Callable[[BaseException | str], bool] = _default_is_repairable,
    on_text: Callable[[str], Any] | None = None,
) -> SheetRepairResult:
    """Closed-loop config-delta repair for any :class:`SheetRepairSpec`.

    When ``system_sections`` is supplied, it is used directly as the system
    prompt sections (superseding ``spec.system_prompt``, ``spec.render_config``,
    ``prose_language``, ``extra_instructions``, and ``context_sections``).
    """
    if isinstance(failure, BaseException) and not is_repairable(failure):
        raise failure
    _ensure_chat_client(client)
    reason, ctx = _failure_details(failure)
    max_rounds = _check_positive_int(max_rounds, "max_rounds")
    max_tool_calls = _check_positive_int(
        max_rounds if max_tool_calls is None else max_tool_calls,
        "max_tool_calls",
    )
    timeout = _check_timeout(timeout)
    _check_on_text(on_text)

    skeleton = await asyncio.to_thread(spec.build_skeleton, raw, config)
    if not isinstance(skeleton, str):
        raise TypeError("build_skeleton must return a string")
    ctx_json = json.dumps(ctx, ensure_ascii=False, default=str)

    if system_sections is not None:
        sections = [s for s in system_sections if isinstance(s, str) and s.strip()]
    else:
        rendered_cfg = spec.render_config(config)
        if not isinstance(rendered_cfg, str):
            raise TypeError("render_config must return a string")
        system_prompt = (
            spec.system_prompt.replace("{config}", rendered_cfg)
            .replace("{failure_reason}", reason)
            .replace("{failure_ctx}", ctx_json)
        )
        sections = [system_prompt]
        if prose_language is not None and prose_language.strip():
            sections.append(_language_section(prose_language))
        if "{config}" not in spec.system_prompt:
            sections.append("# Current config\n" + rendered_cfg)
        if extra_instructions and extra_instructions.strip():
            sections.append("# Extra instructions\n" + extra_instructions.strip())
        for text in context_sections:
            if isinstance(text, str) and text.strip():
                sections.append(text.strip())

    user_lines = [
        "# Deterministic extraction failed",
        f"Reason: {reason}",
        f"Context: {ctx_json}",
        "",
        "# Sheet top skeleton",
    ]
    if coordinate_note:
        user_lines.append(coordinate_note)
    user_lines.append(skeleton)
    user_prompt = "\n".join(user_lines)

    async def _apply(args: dict[str, Any]) -> ToolOutcome:
        relaxed = relax_structured_values(args)
        try:
            override = spec.override_schema.model_validate(relaxed)
        except ValidationError as exc:
            return ToolOutcome(
                result={
                    "ok": False,
                    "error": f"arguments are not a valid {spec.override_schema.__name__}: {exc}",
                    "hint": (
                        "Use only schema fields, include a non-empty reason, and change at least one effective field."
                    ),
                }
            )
        try:
            new_cfg = spec.apply_override(config, override)
            rows, meta = await asyncio.to_thread(spec.try_path, raw, new_cfg)
        except ExtractionError as exc:
            payload: dict[str, Any] = {
                "ok": False,
                "error": exc.reason,
                "ctx": dict(getattr(exc, "ctx", None) or {}),
                "hint": "Adjust the override using the failure reason and retry.",
            }
            if isinstance(exc, ExtractionFailure) and not is_repairable(exc):
                payload["fatal"] = True
                return ToolOutcome(result=payload, abort=exc)
            return ToolOutcome(result=payload)
        except TimeoutError:
            raise
        except Exception as exc:
            return ToolOutcome(
                result={
                    "ok": False,
                    "error": getattr(exc, "reason", f"{type(exc).__name__}: {exc}"),
                    "ctx": dict(getattr(exc, "ctx", None) or {}),
                    "hint": "Adjust the override using the failure reason and retry.",
                }
            )
        return ToolOutcome(
            result={
                "ok": True,
                "rows": len(rows),
                "message": "Python extraction succeeded with the applied override.",
            },
            stop=SheetRepairResult(config=new_cfg, override=override, rows=rows, meta=meta),
        )

    tool = tool_definition(
        "apply_config_override",
        "Apply a structural override and rerun deterministic Python extraction; "
        "returns {ok, rows} or {ok, error, ctx}.",
        spec.override_schema.model_json_schema(),
    )
    result: SheetRepairResult
    result, _ = await run_tool_loop(
        client=client,
        system_prompt="\n\n".join(sections),
        user_prompt=user_prompt,
        tools=[tool],
        handlers={"apply_config_override": _apply},
        max_turns=max_rounds,
        max_tool_calls=max_tool_calls,
        timeout=timeout,
        on_text=on_text,
        error_factory=lambda msg, attempts: LLMRepairError(msg, attempts),
    )
    return result


async def assemble_with_repair(
    raw: bytes,
    sheet_specs: Sequence[SheetSpec],
    output_schema: type[BaseModel],
    *,
    client: ChatClient,
    ctx: Mapping[str, Any] | None = None,
    defaults: Mapping[str, Any] | None = None,
    max_rounds: int = 3,
    timeout: float | None = None,
    context_sections: Sequence[str] = (),
    on_text: Callable[[str], Any] | None = None,
    on_event: Callable[[str, dict[str, Any]], Any] | None = None,
) -> AssemblyResult:
    """Assemble multiple sheets deterministically, falling back to LLM repair per sheet."""
    _ensure_chat_client(client)
    try:
        wb = await asyncio.to_thread(load_workbook, io.BytesIO(raw), data_only=True)
    except Exception as exc:
        raise WorkbookReadError(f"Failed to read workbook: {type(exc).__name__}: {exc}") from exc

    try:
        run_ctx = dict(ctx or {})
        acc: dict[str, Any] = {}
        skipped: list[dict[str, str]] = []
        via: str = "python"
        sheet_matches = _match_all_sheets(wb, sheet_specs)
        await _emit_event(on_event, "sheet_match", {"matches": sheet_matches})

        for spec in sheet_specs:
            ws = find_sheet(wb, spec.name)
            failure: ExtractionFailure | None = None
            if ws is None:
                if not spec.required:
                    entry = {"sheet": spec.name, "reason": "optional sheet not found"}
                    skipped.append(entry)
                    await _emit_event(on_event, "sheet_skipped", entry)
                    continue
                missing_err = ExtractionFailure(
                    f"Missing required sheet: {spec.name!r}; available: {wb.sheetnames}",
                    ctx={"required_sheet": spec.name, "sheets": list(wb.sheetnames)},
                    repairable=spec.sheet_repair,
                )
                if not (spec.sheet_repair and spec.build_repair_spec is not None and spec.repair_config is not None):
                    raise missing_err
                failure = missing_err
            else:
                try:
                    spec.parse(ws, acc, run_ctx)
                    continue
                except ExtractionFailure as exc:
                    if not exc.repairable:
                        raise
                    if not spec.required:
                        entry = {"sheet": spec.name, "reason": exc.reason}
                        skipped.append(entry)
                        await _emit_event(on_event, "sheet_skipped", entry)
                        continue
                    if spec.build_repair_spec is None or spec.repair_config is None:
                        raise
                    failure = exc
                except Exception as exc:
                    if not spec.required:
                        entry = {"sheet": spec.name, "reason": f"{type(exc).__name__}: {exc}"}
                        skipped.append(entry)
                        await _emit_event(on_event, "sheet_skipped", entry)
                        continue
                    raise RuntimeError(f"Sheet {spec.name!r} extractor error: {type(exc).__name__}: {exc}") from exc

            via = "llm_repair"
            await _emit_event(
                on_event,
                "llm_repair",
                {"sheet": spec.name, "reason": failure.reason},
            )
            rspec = spec.build_repair_spec(spec.repair_config, run_ctx)
            repaired = await repair_with_spec(
                raw,
                spec.repair_config,
                failure,
                rspec,
                client=client,
                max_rounds=max_rounds,
                timeout=timeout,
                extra_instructions=spec.repair_instructions or None,
                context_sections=context_sections,
                on_text=on_text,
            )
            if spec.merge_repaired is None:
                raise ExtractionFailure(
                    f"Sheet {spec.name!r} has no merge_repaired callback",
                    repairable=False,
                )
            spec.merge_repaired(acc, repaired)

        return _finalize_assembly(
            acc,
            output_schema,
            defaults=defaults,
            via="llm_repair" if via == "llm_repair" else "python",
            sheet_matches=sheet_matches,
            skipped_sheets=skipped,
        )
    finally:
        wb.close()
